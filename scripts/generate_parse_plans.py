"""Add new workbooks and sheets to the parse plans from the internal inspection report.

Parse plans carry hand-curated fields (``period_overrides``, ``unit_overrides``,
``label_joins``, ``top_level_rows``, ``row_labels``, verification settings, and
so on).  This script never rewrites an existing workbook or sheet entry: it
appends entries only for workbooks and sheets the plans do not list yet, and
leaves a plan file byte-for-byte unchanged when there is nothing to add.  Each
new entry's ``notes`` record the inspection's layout findings so a reviewer
knows which plan fields the sheet may need.
"""
from __future__ import annotations

import argparse
import json
import re
import sys
from pathlib import Path

import yaml

ROOT = Path(__file__).resolve().parent.parent

if str(ROOT) not in sys.path:
    sys.path.insert(0, str(ROOT))

from etl.config import INSPECTION_REPORT, PARSE_PLANS_DIR, dataset_for_program_id  # noqa: E402
from etl.inspect import _layout_summary  # noqa: E402

HEADER = (
    "# Parse plan. Existing entries are curated by hand; "
    "scripts/generate_parse_plans.py only appends new workbooks and sheets.\n"
)

# Plan fields a layout finding may call for, keyed by the finding's opening words.
LAYOUT_HINTS = (
    ("Repeated year headers", "check that every period block is parsed"),
    ("distinct period blocks", "check that every period block is parsed"),
    ("Cumulative period columns", "a period_window may need to list the cumulative columns"),
    ("Period-basis declarations", "rows may need period_overrides"),
    ("Unit transitions", "rows may need unit_overrides"),
    ("Possible wrapped labels", "rows may need label_joins"),
    ("Text in period columns", "text cells may need unit_overrides or a curated value_status"),
)


def _slug_from_workbook(workbook: str) -> str:
    """Derive a stable output dataset slug from workbook filename.

    e.g. '51293-2021-02-childnutrition.xlsx' -> 'childnutrition_2021_02'
    """
    stem = re.sub(r"\.xlsx$", "", workbook, flags=re.IGNORECASE)
    # typical pattern: <id>-<year>-<month>-<program>[_suffix]
    m = re.match(r"^\d+[-_](\d{4})[-_](\d{2})[-_](.+)$", stem)
    if m:
        year, month, prog = m.group(1), m.group(2), m.group(3)
        prog_clean = re.sub(r"[^a-z0-9]+", "_", prog.lower()).strip("_")
        return f"{prog_clean}_{year}_{month}"
    return re.sub(r"[^a-z0-9]+", "_", stem.lower()).strip("_")


def _notes_for(sheet: dict) -> list[str]:
    notes = []
    if sheet.get("has_merged_cells"):
        notes.append("merged cells present — verify header parsing")
    if sheet.get("multiple_tables_flagged"):
        notes.append("multiple logical tables detected — may need manual split")
    if sheet["likely_first_data_row"] is None:
        notes.append("first data row could not be inferred — manual review needed")
    layout = sheet.get("layout")
    if layout and sheet.get("classification") == "data":
        for finding in _layout_summary(layout):
            hint = next((text for prefix, text in LAYOUT_HINTS if prefix in finding), "")
            notes.append(f"layout: {finding}" + (f" — {hint}" if hint else ""))
    if notes:
        notes.insert(0, "generated from the inspection report — review before relying on this entry")
    return notes


def _verification_target(workbook: str, sheet_name: str) -> str:
    stem = re.sub(r"\.xlsx$", "", workbook, flags=re.IGNORECASE)
    m = re.match(r"^\d+[-_](\d{4})[-_](\d{2})[-_](.+)$", stem)
    if m:
        year, month, prog = m.group(1), m.group(2), m.group(3)
        prog_clean = re.sub(r"[^a-z0-9]+", "-", prog.lower()).strip("-")
        return f"cbo-{prog_clean}-{year}-{month}"
    return re.sub(r"[^a-z0-9]+", "-", stem.lower()).strip("-")


def extract_json(report_text: str) -> list[dict]:
    m = re.search(r"## Machine-Readable Summary\s+```json\s+(.*?)```", report_text, re.DOTALL)
    if not m:
        sys.exit("ERROR: Could not find machine-readable JSON section in inspection report.")
    return json.loads(m.group(1))


def _program_id(workbook: str) -> str:
    match = re.match(r"^(\d+)", workbook)
    return match.group(1) if match else "unregistered"


def sheet_entry(workbook: str, sheet: dict, output_dataset: str | None = None) -> dict:
    """Build a parse-plan sheet entry from an inspection profile."""

    include = sheet["classification"] == "data"
    year_columns = list(sheet["fiscal_year_columns"])
    entry: dict = {
        "sheet": sheet["sheet_name"],
        "classification": sheet["classification"],
        "include": include,
        "output_dataset": (output_dataset or _slug_from_workbook(workbook)) if include else None,
        "verification_target": _verification_target(workbook, sheet["sheet_name"]) if include else None,
        "header_rows": sheet["likely_header_rows"],
        "first_data_row": sheet["likely_first_data_row"],
        "year_column_strategy": "column_index" if year_columns else "none",
        "year_columns": year_columns,
        "unit": " ".join((sheet.get("unit_text") or "").split()),
        "notes": _notes_for(sheet),
    }
    return entry


def _dump(value: object) -> str:
    return yaml.safe_dump(value, sort_keys=False, allow_unicode=True)


def _indent(text: str, spaces: int) -> str:
    pad = " " * spaces
    return "".join(pad + line if line.strip() else line for line in text.splitlines(keepends=True))


def _workbook_line_indexes(lines: list[str]) -> dict[str, int]:
    indexes: dict[str, int] = {}
    for index, line in enumerate(lines):
        if line.startswith("- workbook:"):
            name = yaml.safe_load(line[len("- workbook:") :])
            indexes[str(name)] = index
    return indexes


def merge_plan_text(existing_text: str | None, profiles: list[dict]) -> tuple[str | None, list[str]]:
    """Return the plan text with new workbooks/sheets appended, and what was added.

    Existing entries are kept exactly as written.  ``None`` is returned when
    nothing needs to be added, so the caller leaves the file untouched.
    """

    payload = yaml.safe_load(existing_text) if existing_text else None
    existing = (payload or {}).get("workbooks") or []
    known_sheets = {
        str(item.get("workbook")): {str(sheet.get("sheet")).strip() for sheet in item.get("sheets") or []}
        for item in existing
    }
    datasets = {
        str(item.get("workbook")): next(
            (sheet.get("output_dataset") for sheet in item.get("sheets") or [] if sheet.get("include")), None
        )
        for item in existing
    }

    new_workbooks: list[dict] = []
    new_sheets: dict[str, list[dict]] = {}
    added: list[str] = []
    for profile in profiles:
        workbook = profile["workbook"]
        if workbook not in known_sheets:
            new_workbooks.append(
                {"workbook": workbook, "sheets": [sheet_entry(workbook, sheet) for sheet in profile["sheets"]]}
            )
            added.append(workbook)
            continue
        for sheet in profile["sheets"]:
            if sheet["sheet_name"].strip() not in known_sheets[workbook]:
                new_sheets.setdefault(workbook, []).append(sheet_entry(workbook, sheet, datasets.get(workbook)))
                added.append(f"{workbook} / {sheet['sheet_name']}")

    if not added:
        return None, []

    if not existing_text or not existing:
        return HEADER + _dump({"workbooks": new_workbooks}), added

    lines = existing_text.splitlines(keepends=True)
    if lines and not lines[-1].endswith("\n"):
        lines[-1] += "\n"
    # Insert new sheets at the end of their workbook, last workbook first so
    # earlier line numbers stay valid.
    starts = _workbook_line_indexes(lines)
    ordered_starts = sorted(starts.values())
    for workbook in sorted(new_sheets, key=lambda name: starts[name], reverse=True):
        start = starts[workbook]
        following = [index for index in ordered_starts if index > start]
        end = following[0] if following else len(lines)
        while end > start + 1 and not lines[end - 1].strip():
            end -= 1
        lines.insert(end, _indent(_dump(new_sheets[workbook]), 2))
    text = "".join(lines)
    if new_workbooks:
        text += _dump(new_workbooks)
    return text, added


def main(argv: list[str] | None = None) -> int:
    parser = argparse.ArgumentParser(description=__doc__.splitlines()[0])
    parser.add_argument("--report", type=Path, default=INSPECTION_REPORT, help="inspection report to read")
    parser.add_argument("--output-dir", type=Path, default=PARSE_PLANS_DIR, help="parse-plan directory")
    parser.add_argument("--dry-run", action="store_true", help="list what would be added without writing")
    args = parser.parse_args(argv)

    profiles = extract_json(args.report.read_text(encoding="utf-8"))
    profiles_by_program: dict[str, list[dict]] = {}
    for profile in profiles:
        profiles_by_program.setdefault(_program_id(profile["workbook"]), []).append(profile)

    args.output_dir.mkdir(parents=True, exist_ok=True)
    changed = 0
    for program_id, program_profiles in sorted(profiles_by_program.items()):
        dataset = dataset_for_program_id(program_id)
        output_path = args.output_dir / f"{dataset.key if dataset else program_id}.yml"
        existing_text = output_path.read_text(encoding="utf-8") if output_path.exists() else None
        merged, added = merge_plan_text(existing_text, program_profiles)
        if merged is None:
            continue
        changed += 1
        for item in added:
            print(f"{'would add' if args.dry_run else 'added'}: {output_path.name}: {item}")
        if not args.dry_run:
            output_path.write_text(merged, encoding="utf-8")

    total_sheets = sum(len(wb["sheets"]) for wb in profiles)
    print(f"{'Would update' if args.dry_run else 'Updated'} {changed} parse plan file(s) in {args.output_dir}")
    print(f"  Workbooks inspected: {len(profiles)}; sheets inspected: {total_sheets}")
    print("  Existing workbook and sheet entries are never rewritten.")
    return 0


if __name__ == "__main__":
    raise SystemExit(main())
