from __future__ import annotations

import argparse
import json
import re
import zipfile
from pathlib import Path
from typing import Iterable

from openpyxl import load_workbook

from etl.config import INSPECTION_REPORT, RAW_DIR

FISCAL_YEAR_RE = re.compile(r"^(?:fy\s*)?(19|20)\d{2}$", re.IGNORECASE)
UNIT_HINTS = ("million", "billion", "dollar", "percent", "share", "index")
NOTES_HINTS = ("note", "source", "totals may not sum", "n/a", "na")
METADATA_HINTS = ("contents", "about", "overview", "readme", "instructions")
YEAR_TEXT_RE = re.compile(r"^(?:fy\s*|actual,?\s*)?((?:19|20)\d{2})[a-z]?$", re.IGNORECASE)
SPAN_RE = re.compile(r"((?:19|20)\d{2})\s*(?:-|–|—|to|through)\s*((?:19|20)?\d{2})\b", re.IGNORECASE)
OPEN_SPAN_RE = re.compile(r"^((?:19|20)\d{2})\s*[-–—]$")
PERIOD_BASIS_RE = re.compile(
    r"\b(?:by\s+)?(fiscal|calendar|award|school|crop|marketing)\s+year\b|\bdecember\s+31\b|\bend\s+of\s+(?:the\s+)?year\b",
    re.IGNORECASE,
)
UNIT_DECLARATION_RE = re.compile(
    r"^\(?((?:thousands|millions|billions)\s+of\s+[a-z]+|percent|dollars)\b", re.IGNORECASE
)
UNIT_IN_LABEL_RE = re.compile(
    r"\(((?:thousands|millions|billions)\s+of\s+[a-z]+|percent|dollars)\)\s*[a-z]?$", re.IGNORECASE
)
MARKER_RE = re.compile(r"^(?:\*{1,3}|[a-z]|n\.\s?a\.?)$", re.IGNORECASE)
WRAPPED_END_RE = re.compile(
    r"(?:,|\b(?:with|for|of|and|or|to|in|the|on|by|from|including))$", re.IGNORECASE
)
FOOTNOTE_TEXT_RE = re.compile(r"^[a-z]\.\s", re.IGNORECASE)
MAX_EXAMPLES = 10


def _normalize_cell(value: object) -> str:
    if value is None:
        return ""
    return str(value).strip()


def _detect_fiscal_year_columns(rows: Iterable[list[str]]) -> list[int]:
    hits: dict[int, int] = {}
    for row in rows:
        for index, cell in enumerate(row, start=1):
            if FISCAL_YEAR_RE.match(cell):
                hits[index] = hits.get(index, 0) + 1
    return sorted(column for column, count in hits.items() if count >= 1)


def _detect_unit_text(rows: Iterable[list[str]]) -> str | None:
    for row in rows:
        for cell in row:
            lowered = cell.lower()
            if any(hint in lowered for hint in UNIT_HINTS):
                return cell
    return None


def _row_numeric_count(row: list[str]) -> int:
    count = 0
    for cell in row:
        try:
            if cell:
                float(cell.replace(",", ""))
                count += 1
        except ValueError:
            pass
    return count


def _infer_first_data_row(rows: list[list[str]], fiscal_year_columns: list[int]) -> int | None:
    def cell_at(row: list[str], column: int) -> str:
        return row[column - 1] if column <= len(row) else ""

    for row_index, row in enumerate(rows, start=1):
        numeric_count = _row_numeric_count(row)
        has_label = bool(row and row[0])
        has_year_data = any(cell_at(row, column) for column in fiscal_year_columns)
        looks_like_header = bool(fiscal_year_columns) and all(
            FISCAL_YEAR_RE.match(cell_at(row, column) or "") for column in fiscal_year_columns
        )
        if looks_like_header:
            continue
        if has_label and numeric_count >= 1 and (has_year_data or numeric_count >= 2):
            return row_index
    return None


def _infer_header_rows(first_data_row: int | None) -> str:
    if first_data_row is None:
        return "1-1"
    if first_data_row <= 2:
        return "1-1"
    return f"1-{first_data_row - 1}"


def _classify_sheet(
    sheet_name: str,
    rows: list[list[str]],
    fiscal_year_columns: list[int],
    first_data_row: int | None,
) -> str:
    lowered_name = sheet_name.lower()
    all_text = " ".join(cell.lower() for row in rows for cell in row if cell)
    numeric_rows = sum(1 for row in rows if _row_numeric_count(row) >= 2)

    if any(hint in lowered_name for hint in ("note", "notes")) or any(hint in all_text for hint in NOTES_HINTS):
        if numeric_rows <= 1:
            return "notes"
    if any(hint in lowered_name for hint in METADATA_HINTS):
        return "metadata"
    if fiscal_year_columns or (first_data_row is not None and numeric_rows >= 1):
        return "data"
    return "unknown"


def _detect_multiple_tables(rows: list[list[str]], first_data_row: int | None) -> bool:
    if first_data_row is None:
        return False
    data_like_rows = [
        row_index
        for row_index, row in enumerate(rows, start=1)
        if row_index >= first_data_row and _row_numeric_count(row) >= 1 and any(row)
    ]
    if len(data_like_rows) < 3:
        return False
    gaps = [b - a for a, b in zip(data_like_rows, data_like_rows[1:])]
    return any(gap >= 3 for gap in gaps)


def _cell_at(row: list[str], column: int) -> str:
    return row[column - 1] if 0 < column <= len(row) else ""


def _is_number(cell: str) -> bool:
    try:
        float(cell.replace(",", ""))
    except ValueError:
        return False
    return bool(cell)


def _stacked_columns(rows: list[list[str]], row_index: int) -> set[int]:
    """Columns whose year on *row_index* ends a stacked span such as "2025-" / "2029"."""

    stacked: set[int] = set()
    for above in rows[max(0, row_index - 4) : row_index - 1]:
        stacked.update(column for column, cell in enumerate(above, start=1) if OPEN_SPAN_RE.match(cell))
    return stacked


def _header_years(row: list[str], stacked: set[int] = frozenset()) -> dict[int, int] | None:
    """Return ``{column: year}`` when *row* is a year header row.

    A header row has at least three single years that increase by one in
    adjacent columns, never decrease, and sit beside no other numbers.  The
    end year of a stacked cumulative column is left out of the order check.
    """

    years: dict[int, int] = {}
    for column, cell in enumerate(row, start=1):
        text = cell[:-2] if cell.endswith(".0") else cell
        match = YEAR_TEXT_RE.match(text)
        if match:
            years[column] = int(match.group(1))
        elif _is_number(cell) and float(cell.replace(",", "")) != 0:
            return None
    ordered = [years[column] for column in sorted(years) if column not in stacked]
    if len(ordered) < 3 or any(later < earlier for earlier, later in zip(ordered, ordered[1:])):
        return None
    consecutive = sum(
        1
        for column in years
        if column + 1 in years and years[column + 1] == years[column] + 1
    )
    return years if consecutive >= 2 else None


def _row_label(row: list[str], first_period_column: int) -> tuple[int, str] | None:
    for column, cell in enumerate(row[: max(first_period_column - 1, 0)], start=1):
        if cell and not _is_number(cell) and re.search(r"[A-Za-z]", cell):
            return column, cell
    return None


def _next_label_indented(
    rows: list[list[str]], raw_rows: list[list[str]], row_index: int, first_period_column: int
) -> bool:
    """Return whether the next labelled row after *row_index* is indented."""

    for later in range(row_index, min(len(rows), row_index + 4)):
        label = _row_label(rows[later], first_period_column)
        if label:
            return _cell_at(raw_rows[later], label[0]).startswith(" ")
    return False


def _detect_layout(rows: list[list[str]], raw_rows: list[list[str]] | None = None) -> dict:
    """Report layout features that a parse plan may need to account for.

    Each finding lists one-based source rows (and columns where relevant) so a
    reviewer can open the workbook at the right place.
    """

    header_rows: list[dict] = []
    cumulative: list[dict] = []
    for row_index, row in enumerate(rows, start=1):
        stacked = _stacked_columns(rows, row_index)
        years = _header_years(row, stacked)
        if years is None:
            continue
        columns = sorted(column for column in years if column not in stacked)
        header_rows.append(
            {
                "row": row_index,
                "first_year": years[columns[0]],
                "last_year": years[columns[-1]],
                "first_column": columns[0],
                "last_column": columns[-1],
            }
        )
        above_rows = rows[max(0, row_index - 4) : row_index - 1]
        width = max([len(row)] + [len(above) for above in above_rows])
        for column in range(1, width + 1):
            cell = _cell_at(row, column)
            label = ""
            if column in stacked and column in years:
                start = next(
                    _cell_at(above, column) for above in above_rows if OPEN_SPAN_RE.match(_cell_at(above, column))
                )
                label = f"{start}{cell}"
            elif column not in years and SPAN_RE.search(cell):
                label = cell
            elif column not in years:
                # A span such as "2027-2031" on a row above the year row.
                label = next(
                    (
                        _cell_at(above, column)
                        for above in reversed(above_rows)
                        if len(_cell_at(above, column)) <= 40 and SPAN_RE.search(_cell_at(above, column))
                    ),
                    "",
                )
            if label:
                cumulative.append(
                    {
                        "row": row_index,
                        "column": column,
                        "label": label,
                        "between_annual_columns": columns[0] < column < columns[-1],
                    }
                )

    first_header = header_rows[0]["row"] if header_rows else None
    header_row_numbers = {header["row"] for header in header_rows}
    first_period_column = header_rows[0]["first_column"] if header_rows else 2
    period_columns = sorted(
        {c for header in header_rows for c in range(header["first_column"], header["last_column"] + 1)}
        | {c["column"] for c in cumulative}
    )

    basis: list[dict] = []
    units: list[dict] = []
    markers: dict[tuple[int, str], dict] = {}
    wrapped: list[dict] = []
    marker_count = 0
    seen_basis: set[str] = set()
    text_values: dict[int, dict] = {}
    last_unit = None
    previous_label: tuple[int, str, bool] | None = None
    raw_rows = raw_rows or rows
    for row_index, row in enumerate(rows, start=1):
        texts = [cell for cell in row if cell and not _is_number(cell) and not FOOTNOTE_TEXT_RE.match(cell)]
        for text in texts:
            if len(text) <= 120 and PERIOD_BASIS_RE.search(text):
                if text.casefold() not in seen_basis:
                    seen_basis.add(text.casefold())
                    basis.append({"row": row_index, "text": text})
                break
        unit = None
        for text in texts:
            declared = UNIT_DECLARATION_RE.match(text) or UNIT_IN_LABEL_RE.search(text)
            if declared and len(text) <= 120:
                unit = " ".join(declared.group(1).lower().split())
                break
        if unit and unit != last_unit:
            units.append({"row": row_index, "unit": unit, "previous_unit": last_unit})
            last_unit = unit
        if first_header is None or row_index <= first_header:
            continue
        row_text_values: list[str] = []
        for column in period_columns:
            cell = _cell_at(row, column)
            if MARKER_RE.match(cell):
                marker_count += 1
                entry = markers.setdefault(
                    (row_index, cell), {"row": row_index, "marker": cell, "cells": 0}
                )
                entry["cells"] += 1
            elif cell and not _is_number(cell) and re.search(r"[A-Za-z0-9]", cell) and not FOOTNOTE_TEXT_RE.match(cell):
                row_text_values.append(cell.removesuffix(" 00:00:00"))
        label = _row_label(row, first_period_column)
        if label and row_text_values and row_index - 1 not in header_row_numbers:
            text_values[row_index] = {"row": row_index, "values": row_text_values}
        if label and FOOTNOTE_TEXT_RE.match(label[1]):
            label = None
        # Marker-only rows ("*" for under 50,000) are value rows too.
        has_values = any(
            _is_number(_cell_at(row, column)) or MARKER_RE.match(_cell_at(row, column)) for column in period_columns
        )
        if (
            label
            and previous_label
            and previous_label[0] == row_index - 1
            and not previous_label[2]
            and len(previous_label[1]) <= 100
        ):
            continuation = label[1]
            raw = _cell_at(raw_rows[row_index - 1], label[0])
            previous_raw = _cell_at(raw_rows[previous_label[0] - 1], label[0])
            # An indented row beneath a heading is usually its first child;
            # it is a continuation only when no indented sibling follows.
            indented = (
                raw.startswith(" ")
                and not previous_raw.startswith(" ")
                and not _next_label_indented(rows, raw_rows, row_index, first_period_column)
            )
            if WRAPPED_END_RE.search(previous_label[1].rstrip()) or (
                has_values and (continuation[:1].islower() or indented)
            ):
                wrapped.append(
                    {"row": previous_label[0], "continuation_row": row_index, "text": f"{previous_label[1].strip()} {continuation.strip()}"}
                )
        previous_label = (row_index, label[1], has_values) if label else None

    ranges = {
        (header["first_year"], header["last_year"], header["first_column"], header["last_column"])
        for header in header_rows
    }
    return {
        "year_header_rows": header_rows,
        "repeated_year_headers": len(header_rows) > 1,
        "period_blocks": len(ranges),
        "multiple_period_blocks": len(ranges) > 1,
        "cumulative_columns": cumulative,
        "cumulative_between_annual": any(item["between_annual_columns"] for item in cumulative),
        "period_basis_declarations": basis[:MAX_EXAMPLES],
        "unit_transitions": units,
        "marker_cell_count": marker_count,
        "marker_cells": list(markers.values())[:MAX_EXAMPLES],
        "wrapped_labels": wrapped,
        "text_value_cells": list(text_values.values())[:MAX_EXAMPLES],
    }


def _layout_summary(layout: dict) -> list[str]:
    """Return human-readable findings for the markdown report."""

    findings: list[str] = []
    headers = layout["year_header_rows"]
    if layout["repeated_year_headers"]:
        rows = ", ".join(str(header["row"]) for header in headers)
        findings.append(f"Repeated year headers at rows {rows}")
    if layout["multiple_period_blocks"]:
        blocks = "; ".join(
            f"row {header['row']}: {header['first_year']}-{header['last_year']} in columns {header['first_column']}-{header['last_column']}"
            for header in headers
        )
        findings.append(f"{layout['period_blocks']} distinct period blocks ({blocks})")
    if layout["cumulative_columns"]:
        items = ", ".join(
            f"{item['label']} (row {item['row']}, col {item['column']}{', between annual columns' if item['between_annual_columns'] else ''})"
            for item in layout["cumulative_columns"][:MAX_EXAMPLES]
        )
        findings.append(f"Cumulative period columns: {items}")
    if layout["period_basis_declarations"]:
        items = "; ".join(f"row {item['row']}: {item['text']}" for item in layout["period_basis_declarations"])
        findings.append(f"Period-basis declarations: {items}")
    if len(layout["unit_transitions"]) > 1:
        items = ", ".join(f"row {item['row']}: {item['unit']}" for item in layout["unit_transitions"][:MAX_EXAMPLES])
        findings.append(f"Unit transitions: {items}")
    if layout["marker_cell_count"]:
        items = ", ".join(
            f"{item['marker']} on row {item['row']} ({item['cells']} cells)" for item in layout["marker_cells"]
        )
        findings.append(f"Marker-valued cells: {layout['marker_cell_count']}, e.g. {items}")
    if layout["wrapped_labels"]:
        items = "; ".join(
            f"rows {item['row']}-{item['continuation_row']}: {item['text']}" for item in layout["wrapped_labels"][:MAX_EXAMPLES]
        )
        findings.append(f"Possible wrapped labels: {items}")
    if layout["text_value_cells"]:
        items = "; ".join(
            f"row {item['row']}: {', '.join(repr(value) for value in item['values'][:4])}"
            for item in layout["text_value_cells"]
        )
        findings.append(f"Text in period columns: {items}")
    return findings


def _sheet_has_merged_cells(workbook_path: Path, worksheet_xml_path: str | None) -> bool:
    if not worksheet_xml_path:
        return False
    with zipfile.ZipFile(workbook_path) as archive:
        with archive.open(worksheet_xml_path) as sheet_xml:
            for chunk in iter(lambda: sheet_xml.read(4096), b""):
                if b"<mergeCell" in chunk:
                    return True
    return False


def profile_sheet(workbook_path: Path, sheet_name: str) -> dict:
    workbook = load_workbook(workbook_path, read_only=True, data_only=True)
    try:
        worksheet = workbook[sheet_name]
        sheet_state = getattr(worksheet, "sheet_state", "visible")
        has_merged_cells = _sheet_has_merged_cells(workbook_path, getattr(worksheet, "_worksheet_path", None))
        row_count = worksheet.max_row or 0
        column_count = worksheet.max_column or 0

        rows: list[list[str]] = []
        raw_rows: list[list[str]] = []
        for values in worksheet.iter_rows(min_row=1, max_row=row_count, max_col=column_count, values_only=True):
            normalized = [_normalize_cell(value) for value in values]
            rows.append(normalized)
            raw_rows.append(["" if value is None else str(value) for value in values])
    finally:
        workbook.close()

    fiscal_year_columns = _detect_fiscal_year_columns(rows[:10] if rows else [])
    unit_text = _detect_unit_text(rows[:20] if rows else [])
    likely_first_data_row = _infer_first_data_row(rows, fiscal_year_columns)
    likely_header_rows = _infer_header_rows(likely_first_data_row)
    classification = _classify_sheet(sheet_name, rows, fiscal_year_columns, likely_first_data_row)
    if sheet_state != "visible":
        # A hidden sheet is a working table, not part of the publication.
        classification = "hidden"
    multiple_tables_flagged = _detect_multiple_tables(rows, likely_first_data_row)

    return {
        "sheet_name": sheet_name,
        "row_count": row_count,
        "column_count": column_count,
        "has_merged_cells": has_merged_cells,
        "likely_header_rows": likely_header_rows,
        "likely_first_data_row": likely_first_data_row,
        "fiscal_year_columns": fiscal_year_columns,
        "unit_text": unit_text,
        "classification": classification,
        "multiple_tables_flagged": multiple_tables_flagged,
        "layout": _detect_layout(rows, raw_rows),
    }


def inspect_workbook(workbook_path: Path) -> dict:
    workbook = load_workbook(workbook_path, read_only=True, data_only=True)
    try:
        sheet_names = list(workbook.sheetnames)
    finally:
        workbook.close()

    profiles = [profile_sheet(workbook_path, sheet_name) for sheet_name in sheet_names]
    return {"workbook": workbook_path.name, "sheet_count": len(sheet_names), "sheets": profiles}


def render_report(profiles: list[dict]) -> str:
    lines: list[str] = []
    lines.append("# Workbook Inspection Report")
    lines.append("")
    lines.append("Generated by workbook inspection tooling.")
    lines.append("")
    if not profiles:
        lines.append("No `.xlsx` files were found in `data/raw/`.")
        lines.append("")
        return "\n".join(lines) + "\n"

    for workbook_profile in profiles:
        lines.append(f"## {workbook_profile['workbook']}")
        lines.append("")
        lines.append(f"- Sheet count: {workbook_profile['sheet_count']}")
        lines.append("")
        for sheet in workbook_profile["sheets"]:
            lines.append(f"### {sheet['sheet_name']}")
            lines.append("")
            lines.append(f"- Dimensions: {sheet['row_count']} rows x {sheet['column_count']} columns")
            lines.append(f"- Merged cells present: {'yes' if sheet['has_merged_cells'] else 'no'}")
            lines.append(f"- Likely header rows: {sheet['likely_header_rows']}")
            lines.append(
                f"- Likely first data row: {sheet['likely_first_data_row'] if sheet['likely_first_data_row'] is not None else 'unknown'}"
            )
            lines.append(
                f"- Fiscal-year columns: {', '.join(str(column) for column in sheet['fiscal_year_columns']) if sheet['fiscal_year_columns'] else 'none detected'}"
            )
            lines.append(f"- Detected unit text: {sheet['unit_text'] or 'none detected'}")
            lines.append(f"- Classification: `{sheet['classification']}`")
            lines.append(
                f"- Multiple logical tables flagged: {'yes' if sheet['multiple_tables_flagged'] else 'no'}"
            )
            findings = _layout_summary(sheet["layout"]) if sheet["classification"] == "data" else []
            if findings:
                lines.append("- Layout findings:")
                lines.extend(f"  - {finding}" for finding in findings)
            lines.append("")
    lines.append("## Open Questions")
    lines.append("")
    lines.append("- Review any sheets flagged with multiple logical tables before transform planning.")
    lines.append("- Confirm unit strings where detection returned `none detected`.")
    lines.append(
        "- Check layout findings against the sheet's parse plan: period-basis declarations may need "
        "`period_overrides`, unit transitions `unit_overrides`, wrapped labels `label_joins`, and "
        "cumulative columns between annual columns a complete `period_window`."
    )
    lines.append("")
    lines.append("## Machine-Readable Summary")
    lines.append("")
    lines.append("```json")
    lines.append(json.dumps(profiles, indent=2))
    lines.append("```")
    lines.append("")
    return "\n".join(lines)


def run_inspection(input_dir: Path = RAW_DIR, report_path: Path = INSPECTION_REPORT) -> int:
    workbook_paths = []
    if input_dir.exists():
        workbook_paths = sorted(path for path in input_dir.glob("*.xlsx") if path.is_file())
    profiles = [inspect_workbook(workbook_path) for workbook_path in workbook_paths]

    report_path.parent.mkdir(parents=True, exist_ok=True)
    report_path.write_text(render_report(profiles), encoding="utf-8")
    print(f"Inspected {len(workbook_paths)} workbook(s). report={report_path}")
    return 0


def parse_args() -> argparse.Namespace:
    parser = argparse.ArgumentParser(description="Inspect downloaded CBO Excel workbooks and produce an inspection report.")
    parser.add_argument("--input-dir", type=Path, default=RAW_DIR, help="Directory containing downloaded .xlsx files")
    parser.add_argument("--output", type=Path, default=INSPECTION_REPORT, help="Inspection report markdown output path")
    return parser.parse_args()


def main() -> int:
    args = parse_args()
    return run_inspection(input_dir=args.input_dir, report_path=args.output)


if __name__ == "__main__":
    raise SystemExit(main())
