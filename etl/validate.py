"""Verify processed CSV rows against the exact source cells they cite.

The checks here deliberately do not reuse ``etl/transform.py``.  The source
inventory (period headers, observation cells, labels, and units) is rebuilt
from the workbook with separate, simpler rules, so a transform defect cannot
hide itself by being repeated in its own verification.  Only the shared
parse-plan model in ``etl/config.py`` and the rich-text helpers in
``etl/annotations.py`` are common to both.
"""

from __future__ import annotations

import argparse
import csv
import datetime
import math
import re
import sys
from collections import Counter
from dataclasses import dataclass
from pathlib import Path

if sys.path:
    script_dir = Path(__file__).resolve().parent
    if Path(sys.path[0]).resolve() == script_dir:
        sys.path[0] = str(script_dir.parent)

from openpyxl import load_workbook
from openpyxl.cell.rich_text import CellRichText

from etl.annotations import base_label_text, extract_superscript_label, mark_plain_label_markers
from etl.config import (
    PARSE_PLANS_DIR,
    PROCESSED_DIR,
    RAW_DIR,
    VERIFICATION_REPORT,
    ParsePlanError,
    SheetPlan,
    dataset_for_program_id,
    get_output_path,
    load_sheet_plans,
    program_id_from_filename,
)

RELATIVE_TOLERANCE = 0.0001  # 0.01%
VALID_PERIOD_TYPES = {
    "fiscal_year",
    "calendar_year",
    "award_year",
    "school_year",
    "marketing_year",
    "cumulative_fiscal_years",
    "average_annual_growth",
    "period_average",
    "unmapped",
}
VALUE_STATUSES = {"reported", "source_marker", "not_reported"}
REQUIRED_COLUMNS = {
    "program",
    "category",
    "fiscal_year",
    "year",
    "value",
    "value_marker",
    "value_note",
    "value_status",
    "unit",
    "source_file",
    "source_sheet",
    "is_total",
    "program_id",
    "category_path",
    "period_type",
    "period_start_year",
    "period_end_year",
    "period_label",
    "source_row",
    "source_column",
}
MONTH_UNIT = "Month of year"
LEADING_COLUMNS = 2
TRAILING_COLUMNS = 6
_ERROR_LIMIT = 25

_NUMBER_RE = re.compile(r"^\(?\$?\s*[-+]?\d[\d,]*(?:\.\d+)?\)?$")
_MARKER_RE = re.compile(r"^(?:\*{1,3}|\(?[a-z]\)?)$", re.IGNORECASE)
_NOT_AVAILABLE_RE = re.compile(r"^n\.?\s*a\.?$", re.IGNORECASE)
# "n.a." or a dash run printed where a value would go.
_PLACEHOLDER_RE = re.compile(r"^(?:n\.?\s*a\.?|[-\u2013\u2014]{1,3})$", re.IGNORECASE)
_TEXT_MONTH_RE = re.compile(r"^(\d{1,2})\s*/\s*((?:19|20)\d{2})$")
_YEAR_TEXT_RE = re.compile(r"^(?:fy\s*|actual,?\s*)?((?:19|20)\d{2})(?:\s*[a-z]{0,12}\.?|\*{1,3})?$", re.IGNORECASE)
# "2020-2030 (Percent)" under "Average Annual Rate of Growth" is a published
# growth rate over the span.
_GROWTH_HEADER_RE = re.compile(r"^((?:19|20)\d{2})\s*[-–—]\s*((?:19|20)\d{2})\s*\(percent\)$", re.IGNORECASE)
# Other rate or average headers are not period labels.
_RATE_HEADER_RE = re.compile(r"percent|growth|average", re.IGNORECASE)
_RANGE_RE = re.compile(r"((?:19|20)\d{2})\s*(?:-|–|—|to|through)\s*((?:19|20)?\d{2})\b", re.IGNORECASE)
# "66 and" above "4 months": one age, in years.
_AGE_WHOLE_RE = re.compile(r"^(\d{2})\s+and$", re.IGNORECASE)
_AGE_MONTHS_RE = re.compile(r"^(\d{1,2})\s+months?$", re.IGNORECASE)
_NOTE_START_RE = re.compile(r"^(?:notes?|sources?)\s*[:.]", re.IGNORECASE)
_LABEL_UNIT_RE = re.compile(
    r"\((percent|dollars|(?:thousands|millions|billions) of [a-z ]+?)\)\s*\**\s*$",
    re.IGNORECASE,
)
# A row labeled only by its unit, such as "(Millions of people)" beneath
# "Total Enrolled Within a Fiscal Year", takes its category from the label
# above it.
_UNIT_ONLY_RE = re.compile(
    r"^\(?(?:percent|dollars(?: per [a-z ]+)?|(?:thousands|millions|billions) of [a-z ]+)"
    r"(?:,? by [a-z ]+ year)?\)?$",
    re.IGNORECASE,
)
# Every unit must be a short, well-formed measure phrase; anything else means a
# heading, title, or note leaked into the unit column.
_UNIT_LEXICON_RE = re.compile(
    r"^(?:(?:Thousands|Millions|Billions) of [A-Za-z0-9 ]{1,30}"
    r"|(?:Dollars|Pounds|Bushels)(?: per [a-z]{1,20})?"
    r"|Percent(?: of [a-z ]{1,25})?"
    r"|Number (?:of [a-z ]{1,30}|per year)"
    r"|Acres|People|Weeks|Thousands|Ratio|Index ratio|Month of year|Years of age)$"
)
_TOTAL_LABEL_RE = re.compile(r"^(?:sub)?total\b|\btotal\s*$", re.IGNORECASE)


@dataclass(frozen=True)
class HeaderPeriod:
    """A period label read directly from a header cell."""

    column: int
    start_year: int
    end_year: int
    cumulative: bool


@dataclass(frozen=True)
class SourceCell:
    """What one source cell reports, independent of any transform logic."""

    kind: str  # number, month, marker, not_available, blank
    value: float | None
    marker: str
    period: HeaderPeriod | None
    in_window: bool


@dataclass(frozen=True)
class YearComparison:
    fiscal_year: int
    source_total: float
    processed_total: float
    absolute_diff: float
    relative_diff: float | None
    passed: bool


@dataclass(frozen=True)
class VerificationResult:
    plan: SheetPlan
    status: str
    mode: str
    absolute_tolerance: float
    relative_tolerance: float
    comparisons: list[YearComparison]
    source_cells: int
    processed_rows: int
    matched_cells: int
    missing_cells: int
    duplicate_cells: int
    unexpected_cells: int
    invalid_rows: int
    notes: list[str]
    error_details: list[str]


def _absolute_tolerance_for_unit(unit: str) -> float:
    lowered = unit.lower()
    if "billion" in lowered:
        return 0.001
    if "million" in lowered:
        return 0.01
    if "thousand" in lowered:
        return 1.0
    if "percent" in lowered or "share" in lowered or "rate" in lowered:
        return 0.001
    return 0.01


def _target_name(plan: SheetPlan) -> str:
    return plan.verification_target or f"{plan.output_dataset}:{plan.sheet}"


def _read_dataset(path: Path) -> tuple[list[dict[str, str]], list[str]]:
    if not path.exists():
        return [], []
    with path.open(encoding="utf-8", newline="") as handle:
        reader = csv.DictReader(handle)
        return list(reader), list(reader.fieldnames or [])


def _text(value: object) -> str:
    if value is None or isinstance(value, (int, float, datetime.date, datetime.datetime)):
        return ""
    return " ".join(str(value).split())


def _source_number(value: object) -> float | None:
    if isinstance(value, bool) or value is None:
        return None
    if isinstance(value, (int, float)):
        return float(value)
    text = _text(value)
    if not text or not _NUMBER_RE.match(text):
        return None
    normalized = text.replace("$", "").replace(",", "").replace(" ", "")
    negative = normalized.startswith("(") and normalized.endswith(")")
    number = float(normalized.strip("()"))
    return -number if negative else number


def _source_month(value: object, year: int | None) -> int | None:
    if isinstance(value, (datetime.datetime, datetime.date)):
        month, cell_year = value.month, value.year
    else:
        match = _TEXT_MONTH_RE.match(_text(value))
        if not match or not 1 <= int(match.group(1)) <= 12:
            return None
        month, cell_year = int(match.group(1)), int(match.group(2))
    if year is not None and cell_year != year:
        return None
    return month


def _source_age(worksheet, row: int, column: int) -> float | None:
    whole = _AGE_WHOLE_RE.match(_text(worksheet.cell(row=row, column=column).value))
    months = _AGE_MONTHS_RE.match(_text(worksheet.cell(row=row + 1, column=column).value))
    if not whole or not months or int(months.group(1)) > 11:
        return None
    return int(whole.group(1)) + int(months.group(1)) / 12


def _header_period(column: int, value: object) -> HeaderPeriod | None:
    """Read a period from a header cell: a year, or a span such as 2027-2031."""

    if isinstance(value, bool) or isinstance(value, (datetime.date, datetime.datetime)):
        return None
    if isinstance(value, (int, float)):
        if float(value).is_integer() and 1900 <= int(value) <= 2100:
            return HeaderPeriod(column, int(value), int(value), False)
        return None
    text = _text(value)
    growth = _GROWTH_HEADER_RE.match(text)
    if growth and int(growth.group(1)) < int(growth.group(2)):
        return HeaderPeriod(column, int(growth.group(1)), int(growth.group(2)), True)
    if not text or len(text) > 40 or _RATE_HEADER_RE.search(text):
        return None
    single = _YEAR_TEXT_RE.match(text)
    if single:
        year = int(single.group(1))
        return HeaderPeriod(column, year, year, False)
    span = _RANGE_RE.search(text)
    if span and len(text) <= 30:
        start = int(span.group(1))
        end_text = span.group(2)
        end = int(end_text) if len(end_text) == 4 else (start // 100) * 100 + int(end_text)
        if end <= start:
            end += 100
        return HeaderPeriod(column, start, end, end - start > 1)
    return None


def _header_row(worksheet, row: int, columns: range, *, initial_header: bool = False) -> dict[int, HeaderPeriod] | None:
    """Return the periods on *row* when it is a year header row.

    An initial header may consist solely of one year. Otherwise it
    carries at least two single years in adjacent columns that
    increase by one, its single years never decrease from left to right, and
    it holds no other numbers.  Data rows whose values happen to look like
    years (2020, 2065, 2061, ...) fail at least one of these tests.
    """

    periods: dict[int, HeaderPeriod] = {}
    for column in columns:
        value = worksheet.cell(row=row, column=column).value
        period = _header_period(column, value)
        if period is not None:
            periods[column] = period
        elif _source_number(value) not in (None, 0):
            # A number that is not a year (1888 beside 1981, 1982) marks a
            # data row; a stray 0 is a placeholder some headers carry.
            return None
    for column, period in list(periods.items()):
        if period.cumulative:
            continue
        # A stacked cumulative header: "2025-" above "2029".
        for above in range(max(1, row - 2), row):
            match = re.fullmatch(r"((?:19|20)\d{2})\s*[-–—]", _text(worksheet.cell(row=above, column=column).value))
            if match and int(match.group(1)) < period.end_year:
                periods[column] = HeaderPeriod(column, int(match.group(1)), period.end_year, True)
                break
    singles = sorted(
        (column, period.start_year) for column, period in periods.items() if not period.cumulative
    )
    if initial_header and len(periods) == len(singles) == 1:
        column, _ = singles[0]
        if periods[column].start_year == periods[column].end_year and all(
            cell.column == column or cell.value in (None, "") for cell in worksheet[row]
        ):
            return periods
    consecutive = any(
        later[0] == earlier[0] + 1 and later[1] == earlier[1] + 1
        for earlier, later in zip(singles, singles[1:])
    )
    increasing = all(later[1] >= earlier[1] for earlier, later in zip(singles, singles[1:]))
    if not consecutive or not increasing:
        return None
    right = max(periods)
    while True:
        value = worksheet.cell(row=row, column=right + 1).value
        following = _header_period(right + 1, value)
        previous = periods[right]
        if not following or (
            following.start_year != previous.start_year + 1 or following.end_year != previous.end_year + 1
        ):
            break
        periods[right + 1] = following
        right += 1
    if _text(value).casefold() == "total":
        annual = list(periods.values())
        if all(p.start_year == p.end_year for p in annual) and all(
            b.column == a.column + 1 and b.end_year == a.end_year + 1 for a, b in zip(annual, annual[1:])
        ):
            periods[right + 1] = HeaderPeriod(right + 1, annual[0].start_year, annual[-1].end_year, True)
    return periods


def _label_text(worksheet, row: int, first_period_column: int) -> str:
    parts = [
        _text(worksheet.cell(row=row, column=column).value)
        for column in range(1, first_period_column)
    ]
    return " ".join(part for part in parts if part)


def _ambiguous_key_errors(rows: list[dict[str, str]]) -> list[str]:
    """Two distinct source cells cannot identify the same series and period."""

    groups: dict[tuple[str, ...], list[tuple[int, int]]] = {}
    for row in rows:
        source_row = _integer_field(row, "source_row")
        source_column = _integer_field(row, "source_column")
        if source_row is None or source_column is None:
            continue
        bounds = (row.get("period_start_year", ""), row.get("period_end_year", ""))
        period = bounds if any(bounds) else (row.get("period_label", ""),)
        key = (row.get("category_path", ""), row.get("unit", ""), row.get("period_type", ""), *period)
        groups.setdefault(key, []).append((source_row, source_column))
    conflicts = set()
    for key, coordinates in groups.items():
        if len(set(coordinates)) > 1:
            conflicts.add((key[0], tuple(sorted(set(coordinates)))))
    return [
        f"cells {coordinates} share category_path {path!r}, period and unit"
        for path, coordinates in sorted(conflicts)
    ]


def _optional_cell(cell: SourceCell) -> bool:
    """A placeholder under a multiyear total outside the configured window.

    "n.a." there can mean the span does not apply to a calendar-year row, so
    the converter may leave it out.
    """

    return cell.kind == "not_available" and not cell.in_window and cell.period is not None and cell.period.cumulative


def _marker_text(text: str) -> str:
    """Return a footnote marker as recorded: "(k)" is the letter k."""

    return text.strip("()").lower() if not text.startswith("*") else text


def _source_inventory(worksheet, plan: SheetPlan) -> tuple[dict[tuple[int, int], SourceCell], dict[int, str]]:
    """Return every source cell that should appear in the output, and row labels.

    Expected cells are numbers, months, and markers under a year header, on a
    labeled row between the header and the notes, plus every configured
    budget-window cell of such a row.  "n.a." and dash placeholders are
    expected on any row that also reports a number or marker.
    """

    planned = set(plan.year_columns) | set(plan.period_window)
    if planned:
        # An actual-year column can sit just left of the planned projection years.
        columns = range(max(2, min(planned) - LEADING_COLUMNS), max(planned) + TRAILING_COLUMNS + 1)
    else:
        columns = range(2, min(worksheet.max_column, 200) + 1)
    window = set(plan.period_window)
    expected: dict[tuple[int, int], SourceCell] = {}
    labels: dict[int, str] = {}
    header: dict[int, HeaderPeriod] = {}
    in_notes = False
    for row in range(1, worksheet.max_row + 1):
        found = _header_row(worksheet, row, columns, initial_header=not header)
        if found:
            # Multiyear totals are often labeled on the row above the years.
            for above in range(max(1, row - 3), row):
                for column in columns:
                    if column in found:
                        continue
                    above_value = worksheet.cell(row=above, column=column).value
                    period = _header_period(column, above_value)
                    if period is not None and period.cumulative:
                        found[column] = period
                    elif (
                        period is not None
                        and re.match(r"\s*actual\b", _text(above_value), re.IGNORECASE)
                        and worksheet.cell(row=row, column=column).value in (None, "")
                    ):
                        # "Actual,\n2023" printed above the projection-year row.
                        found[column] = period
            header = found
            in_notes = False
            continue
        if not header:
            continue
        first_column = min(header)
        label = _label_text(worksheet, row, first_column) or plan.row_label(row)
        if label:
            labels[row] = label
        if _NOTE_START_RE.match(label):
            in_notes = True
        if in_notes:
            continue
        cells: dict[int, SourceCell] = {}
        placeholders: dict[int, SourceCell] = {}
        for column, period in header.items():
            value = worksheet.cell(row=row, column=column).value
            number = _source_number(value)
            if number is not None:
                cells[column] = SourceCell("number", number, "", period, column in window)
                continue
            month = _source_month(value, period.end_year)
            if month is not None:
                cells[column] = SourceCell("month", float(month), "", period, column in window)
                continue
            age = _source_age(worksheet, row, column)
            if age is not None:
                cells[column] = SourceCell("number", age, "", period, column in window)
                continue
            text = _text(value)
            if _MARKER_RE.match(text):
                cells[column] = SourceCell("marker", None, _marker_text(text), period, column in window)
            elif _PLACEHOLDER_RE.match(text):
                placeholders[column] = SourceCell("not_available", None, text, period, column in window)
        if not cells:
            # A row of placeholders alone is a heading with nothing reported.
            continue
        cells.update(placeholders)
        for column in window:
            if column in cells or column not in header:
                continue
            text = _text(worksheet.cell(row=row, column=column).value)
            if _NOT_AVAILABLE_RE.match(text):
                cells[column] = SourceCell("not_available", None, text, header[column], True)
            elif not text:
                cells[column] = SourceCell("blank", None, "", header[column], True)
        for column, cell in cells.items():
            expected[(row, column)] = cell
    if not header:
        return _comparison_inventory(worksheet, plan)
    return expected, labels


def _comparison_inventory(worksheet, plan: SheetPlan) -> tuple[dict[tuple[int, int], SourceCell], dict[int, str]]:
    """Inventory a table without a year-header row, such as a comparison of
    projections with actual values.

    Every number or marker to the right of a row label, from the first data
    row to the notes, is expected; periods are not checked because these
    tables state them in prose.
    """

    first_row = plan.first_data_row or plan.header_end_row + 1
    width = min(worksheet.max_column, 200)
    expected: dict[tuple[int, int], SourceCell] = {}
    labels: dict[int, str] = {}
    for row in range(first_row, worksheet.max_row + 1):
        values = [(column, worksheet.cell(row=row, column=column).value) for column in range(1, width + 1)]
        numbers = [column for column, value in values if _source_number(value) is not None]
        entries = numbers + [
            column
            for column, value in values
            if column > 1 and (_MARKER_RE.match(_text(value)) or _PLACEHOLDER_RE.match(_text(value)))
        ]
        has_observation = bool(numbers) or any(col > 1 and _MARKER_RE.match(_text(v)) for col, v in values)
        label_end = min(entries) if has_observation else width + 1
        label = _label_text(worksheet, row, label_end)
        if label:
            labels[row] = label
        if _NOTE_START_RE.match(label):
            break
        if not label:
            continue
        for column, value in values:
            if column < label_end:
                continue
            number = _source_number(value)
            if number is not None:
                expected[(row, column)] = SourceCell("number", number, "", None, False)
            elif _MARKER_RE.match(_text(value)):
                expected[(row, column)] = SourceCell("marker", None, _marker_text(_text(value)), None, False)
            elif _PLACEHOLDER_RE.match(_text(value)):
                expected[(row, column)] = SourceCell("not_available", None, _text(value), None, False)
    return expected, labels


def _integer_field(row: dict[str, str], field: str) -> int | None:
    text = (row.get(field) or "").strip()
    if not text:
        return None
    try:
        value = float(text)
    except ValueError:
        return None
    return int(value) if value.is_integer() else None


def _period_errors(row: dict[str, str], cell: SourceCell | None, plan: SheetPlan) -> list[str]:
    errors: list[str] = []
    period_type = (row.get("period_type") or "").strip()
    start_year = _integer_field(row, "period_start_year")
    end_year = _integer_field(row, "period_end_year")
    fiscal_year = _integer_field(row, "fiscal_year")
    year = _integer_field(row, "year")
    if period_type not in VALID_PERIOD_TYPES:
        return [f"invalid period_type {period_type!r}"]
    if period_type == "fiscal_year":
        if fiscal_year is None or fiscal_year != end_year or start_year != end_year:
            errors.append("fiscal-year fields are inconsistent")
    elif fiscal_year is not None:
        errors.append("non-fiscal period populated fiscal_year")
    single_year = start_year is not None and start_year == end_year
    if single_year and year != end_year:
        errors.append("single-year observation is missing its year")
    if not single_year and year is not None:
        errors.append("multiyear or unmapped period populated year")
    if period_type == "cumulative_fiscal_years" and (
        start_year is None or end_year is None or start_year >= end_year
    ):
        errors.append("invalid cumulative-year range")
    source_row = _integer_field(row, "source_row") or 0
    override = plan.period_override(source_row)
    if override and period_type != "cumulative_fiscal_years" and period_type != override:
        errors.append(f"period_type {period_type!r} ignores parse-plan override {override!r}")
    if cell is not None and cell.period is not None:
        period = cell.period
        if period.cumulative:
            if (start_year, end_year) != (period.start_year, period.end_year):
                errors.append("period bounds do not match source header")
            if period_type not in {
                "cumulative_fiscal_years",
                "average_annual_growth",
                "period_average",
                "award_year",
                "school_year",
                "unmapped",
            }:
                errors.append(f"multiyear source period recorded as {period_type!r}")
        elif period.start_year == period.end_year and end_year != period.end_year:
            # A lone value labeled "Estimated Surplus Entering Fiscal Year 2022"
            # takes the year its label names.
            named = re.search(r"\bfiscal\s+year\s+((?:19|20)\d{2})\b", row.get("category") or "", re.IGNORECASE)
            if not named or int(named.group(1)) != end_year:
                errors.append("period year does not match source header")
        elif period.start_year != period.end_year and (
            (start_year, end_year) != (period.start_year, period.end_year)
            or period_type not in {"award_year", "school_year"}
        ):
            errors.append("academic year does not match source header")
    return errors


def _value_errors(row: dict[str, str], cell: SourceCell, unit: str, excel_cell) -> list[str]:
    value_text = (row.get("value") or "").strip()
    marker = (row.get("value_marker") or "").strip()
    status = (row.get("value_status") or "").strip()
    try:
        value = float(value_text) if value_text else None
    except ValueError:
        return [f"value {value_text!r} is not numeric"]
    if cell.kind in {"number", "month"}:
        errors = []
        assert cell.value is not None
        expected = cell.value
        tolerance = _absolute_tolerance_for_unit(unit)
        if unit.startswith("Percent"):
            # Compare in percentage points, not Excel's fractional storage
            # units. Quoted and escaped percent signs do not scale a number.
            sections = re.sub(r'"[^"]*"|\\.|_.|\*.', "", excel_cell.number_format).split(";")
            index = 1 if expected < 0 and len(sections) > 1 else 2 if expected == 0 and len(sections) > 2 else 0
            if isinstance(excel_cell.value, (int, float)) and "%" in sections[index]:
                expected *= 100
            tolerance = 1e-12
        if value is None or marker or not math.isclose(value, expected, abs_tol=tolerance, rel_tol=1e-14):
            errors.append(f"value {value_text!r} does not match source {expected!r}")
        if status != "reported":
            errors.append(f"value_status {status!r} for a reported source value")
        if cell.kind == "month" and unit != MONTH_UNIT:
            errors.append(f"month value has unit {unit!r}")
        return errors
    if cell.kind == "marker":
        if value is not None or marker != cell.marker or status != "source_marker":
            return [f"marker {marker!r}/{status!r} does not match source marker {cell.marker!r}"]
        return []
    if value is not None or status != "not_reported" or marker not in {"", cell.marker}:
        return [f"blank or n.a. budget-window cell recorded as {value_text!r}/{marker!r}/{status!r}"]
    return []


def _status_errors(row: dict[str, str]) -> list[str]:
    value = (row.get("value") or "").strip()
    marker = (row.get("value_marker") or "").strip()
    status = (row.get("value_status") or "").strip()
    if status not in VALUE_STATUSES:
        return [f"invalid value_status {status!r}"]
    if status == "reported" and (not value or marker):
        return ["reported row must have a value and no marker"]
    if status == "source_marker" and (value or not marker):
        return ["source_marker row must have a marker and no value"]
    if status == "not_reported" and value:
        return ["not_reported row must not have a value"]
    return []


@dataclass
class _SheetText:
    """Base-label text on a worksheet, used to check category paths."""

    label_rows: dict[str, set[int]]
    marked_labels: set[str]


def _sheet_text(worksheet, rich_values: dict[tuple[int, int], object]) -> _SheetText:
    label_rows: dict[str, set[int]] = {}
    row_texts: dict[int, list[str]] = {}
    for row in worksheet.iter_rows():
        for cell in row:
            text = _text(cell.value).casefold()
            if not text:
                continue
            label_rows.setdefault(text, set()).add(cell.row)
            # The transform writes "a / b" labels as "a/b" so they stay one
            # category_path level.
            label_rows.setdefault(text.replace(" / ", "/"), set()).add(cell.row)
            row_texts.setdefault(cell.row, []).append(text)
    rows = sorted(row_texts)
    for index, row in enumerate(rows):
        for later in rows[index + 1 : index + 4]:
            if later - row > 3:
                break
            for first in row_texts[row]:
                for second in row_texts[later]:
                    label_rows.setdefault(f"{first} {second}", set()).add(row)
        # Labels wrapped across three printed lines (chained label_joins).
        if row + 1 in row_texts and row + 2 in row_texts:
            for first in row_texts[row]:
                for second in row_texts[row + 1]:
                    for third in row_texts[row + 2]:
                        label_rows.setdefault(f"{first} {second} {third}", set()).add(row)
    marked = set()
    for value in rich_values.values():
        label = value
        if label is not None and label.raw_label != label.base_label:
            marked.add(" ".join(label.raw_label.split()).casefold())
    return _SheetText(label_rows, marked)


def _path_errors(row: dict[str, str], source_row: int, label: str, sheet_text: _SheetText,
                 unnamed_group: str = "") -> list[str]:
    errors: list[str] = []
    category = (row.get("category") or "").strip()
    category_path = (row.get("category_path") or "").strip()
    if not category or _source_number(category) is not None:
        errors.append("category is blank or numeric")
    if not category_path:
        return errors + ["category_path is blank"]
    parts = [part.strip() for part in category_path.split(" / ")]
    if parts[-1] != category:
        errors.append("category_path does not end with category")
    if unnamed_group and parts[-2:-1] != [unnamed_group]:
        errors.append(f"category_path is missing the source group {unnamed_group!r}")
    if (
        label
        and not _UNIT_ONLY_RE.match(label)
        and label.casefold() not in category.casefold()
        and category.casefold() not in label.casefold()
    ):
        errors.append(f"category {category!r} does not match source label {label!r}")
    for part in parts[1:]:
        if part == unnamed_group:
            continue
        key = " ".join(part.split()).casefold()
        if key in sheet_text.marked_labels:
            errors.append(f"path component {part!r} keeps a superscript marker")
        rows = sheet_text.label_rows.get(key)
        if not rows:
            errors.append(f"path component {part!r} does not appear in the source")
        elif min(rows) > source_row:
            errors.append(f"path component {part!r} first appears below the row it heads")
    return errors


def _top_level_errors(row: dict[str, str], plan: SheetPlan, source_row: int, sheet_text: _SheetText) -> list[str]:
    """Rows at or below a plan top-level row cannot sit under a heading above it."""

    breaks = [item for item in plan.top_level_rows if item <= source_row]
    if not breaks:
        return []
    boundary = max(breaks)
    parts = [part.strip() for part in (row.get("category_path") or "").split(" / ")]
    errors = []
    for part in parts[1:-1]:
        key = " ".join(part.split()).casefold()
        rows = sheet_text.label_rows.get(key, ())
        if rows and not any(boundary <= r <= source_row for r in rows):
            errors.append(f"path component {part!r} is above top-level row {boundary}")
    return errors


def _unit_errors(row: dict[str, str], plan: SheetPlan, source_row: int, label: str) -> list[str]:
    unit = (row.get("unit") or "").strip()
    if not unit:
        return ["unit is blank"]
    if not _UNIT_LEXICON_RE.match(unit):
        return [f"unit {unit!r} is not a recognized measure phrase"]
    override = plan.unit_override(source_row)
    if override:
        return [] if unit.casefold() == override.casefold() else [f"unit {unit!r} ignores parse-plan override {override!r}"]
    if unit == MONTH_UNIT:
        return []
    declared = _LABEL_UNIT_RE.search(label)
    if declared and not unit.casefold().startswith(declared.group(1).casefold()):
        return [f"unit {unit!r} contradicts source row unit {declared.group(1)!r}"]
    return []


def _hidden_coordinates(worksheet) -> tuple[set[int], set[int]]:
    """Return the rows and columns hidden from the published table."""

    rows = {index for index, dimension in worksheet.row_dimensions.items() if dimension.hidden}
    columns: set[int] = set()
    for dimension in worksheet.column_dimensions.values():
        if dimension.hidden and dimension.min and dimension.max:
            columns.update(range(dimension.min, dimension.max + 1))
    return rows, columns


def _flattened_sheet(workbook, sheet_name: str):
    """Return the visible sheet content: rich text flattened, hidden cells blank."""

    worksheet = workbook[sheet_name]
    hidden_rows, hidden_columns = _hidden_coordinates(worksheet)
    rich: dict[tuple[int, int], object] = {}
    for row in worksheet.iter_rows():
        for cell in row:
            if cell.value is not None and (cell.row in hidden_rows or cell.column in hidden_columns):
                cell.value = None
    mark_plain_label_markers(worksheet)
    for row in worksheet.iter_rows():
        for cell in row:
            if isinstance(cell.value, CellRichText):
                rich[(cell.row, cell.column)] = extract_superscript_label(cell)
                cell.value = base_label_text(cell.value)
    worksheet.hidden_rows = hidden_rows
    worksheet.hidden_columns = hidden_columns
    return worksheet, rich


def _direct_result(
    plan: SheetPlan,
    worksheet,
    rich_values: dict[tuple[int, int], object],
    dataset_rows: list[dict[str, str]],
    fieldnames: list[str],
) -> VerificationResult:
    scoped_rows = [
        row
        for row in dataset_rows
        if row.get("source_file") == plan.workbook and (row.get("source_sheet") or "").strip() == plan.sheet.strip()
    ]
    expected, labels = _source_inventory(worksheet, plan)
    sheet_text = _sheet_text(worksheet, rich_values)
    comparison_sections = [
        (first, last, _text(worksheet.cell(first, 1).value).replace(" / ", "/"))
        for first, last in plan.comparison_sections
    ]
    section_labels = {heading for _, _, heading in comparison_sections}
    for item in plan.row_labels:
        sheet_text.label_rows.setdefault(" ".join(item.value.split()).casefold(), set()).update(
            range(item.first_row, item.last_row + 1)
        )
    errors: list[str] = []
    missing_columns = REQUIRED_COLUMNS - set(fieldnames)
    if missing_columns:
        errors.append(f"processed schema missing: {', '.join(sorted(missing_columns))}")
    program_id = program_id_from_filename(plan.workbook)
    dataset = dataset_for_program_id(program_id)

    coordinates: list[tuple[int, int]] = []
    invalid_rows = 0
    matched_cells = 0
    for index, row in enumerate(scoped_rows, start=2):
        source_row = _integer_field(row, "source_row")
        source_column = _integer_field(row, "source_column")
        if source_row is None or source_column is None or source_row < 1 or source_column < 1:
            invalid_rows += 1
            errors.append(f"CSV row {index}: invalid source coordinate")
            continue
        coordinate = (source_row, source_column)
        coordinates.append(coordinate)
        if source_row in getattr(worksheet, "hidden_rows", ()) or source_column in getattr(
            worksheet, "hidden_columns", ()
        ):
            invalid_rows += 1
            errors.append(f"CSV row {index} (R{source_row}C{source_column}): cell is hidden in the source")
            continue
        cell = expected.get(coordinate)
        unit = (row.get("unit") or "").strip()
        label = labels.get(source_row, "")
        row_errors = _status_errors(row)
        if row.get("source_sheet") != worksheet.title:
            row_errors.append("source_sheet is not the exact workbook tab name")
        if cell is not None:
            value_errors = _value_errors(row, cell, unit, worksheet.cell(*coordinate))
            if value_errors:
                row_errors.extend(value_errors)
            else:
                matched_cells += 1
        if (row.get("program_id") or "").strip() != program_id:
            row_errors.append("program_id mismatch")
        if dataset is not None and (row.get("program") or "").strip() != dataset.title:
            row_errors.append("program label mismatch")
        row_errors.extend(_path_errors(row, source_row, label, sheet_text, plan.unnamed_group(source_row)))
        if comparison_sections:
            ancestors = (row.get("category_path") or "").split(" / ")[:-1]
            expected_sections = [heading for first, last, heading in comparison_sections if first < source_row <= last]
            if [part for part in ancestors if part in section_labels] != expected_sections:
                row_errors.append(f"comparison row does not belong to printed section(s) {expected_sections}")
        row_errors.extend(_top_level_errors(row, plan, source_row, sheet_text))
        row_errors.extend(_unit_errors(row, plan, source_row, label))
        row_errors.extend(_period_errors(row, cell, plan))
        category = (row.get("category") or "").strip()
        if source_row in plan.non_total_rows:
            if (row.get("is_total") or "").strip().lower() != "false":
                row_errors.append("non-total row must have is_total=false")
        elif (
            (_TOTAL_LABEL_RE.search(category) or source_row in plan.total_rows)
            and not re.search(r"\band\s+total\b", category, re.IGNORECASE)
            and (row.get("is_total") or "").strip().lower() != "true"
        ):
            row_errors.append("total row is not flagged is_total")
        if row_errors:
            invalid_rows += 1
            errors.append(f"CSV row {index} (R{source_row}C{source_column}): " + "; ".join(row_errors))

    errors.extend(_ambiguous_key_errors(scoped_rows))
    counts = Counter(coordinates)
    duplicate_cells = sum(count - 1 for count in counts.values() if count > 1)
    processed_coordinates = set(coordinates)
    missing = sorted(
        coordinate
        for coordinate in set(expected) - processed_coordinates
        if not _optional_cell(expected[coordinate])
    )
    unexpected = sorted(processed_coordinates - set(expected))
    if duplicate_cells:
        errors.append(f"{duplicate_cells} duplicate source-cell references")
    if missing:
        errors.append(f"{len(missing)} source cells omitted; first: {missing[:5]}")
    if unexpected:
        errors.append(f"{len(unexpected)} processed coordinates outside the source inventory; first: {unexpected[:5]}")
    if not scoped_rows:
        errors.append("no processed rows matched source_file/source_sheet scope")

    return VerificationResult(
        plan=plan,
        status="FAIL" if errors else "PASS",
        mode="direct source-cell",
        absolute_tolerance=_absolute_tolerance_for_unit(plan.unit),
        relative_tolerance=RELATIVE_TOLERANCE,
        comparisons=[],
        source_cells=len(expected),
        processed_rows=len(scoped_rows),
        matched_cells=matched_cells,
        missing_cells=len(missing),
        duplicate_cells=duplicate_cells,
        unexpected_cells=len(unexpected),
        invalid_rows=invalid_rows,
        notes=[],
        error_details=errors[:_ERROR_LIMIT],
    )


def _missing_result(plan: SheetPlan, message: str) -> VerificationResult:
    return VerificationResult(
        plan=plan,
        status="FAIL",
        mode="direct source-cell",
        absolute_tolerance=_absolute_tolerance_for_unit(plan.unit),
        relative_tolerance=RELATIVE_TOLERANCE,
        comparisons=[],
        source_cells=0,
        processed_rows=0,
        matched_cells=0,
        missing_cells=0,
        duplicate_cells=0,
        unexpected_cells=0,
        invalid_rows=0,
        notes=[],
        error_details=[message],
    )


def check_release_metadata(
    metadata: dict[str, object],
    plans: dict[tuple[str, str], SheetPlan] | None = None,
) -> list[str]:
    """Return problems with a release's footnotes, bindings, and table notes."""

    problems: list[str] = []
    plans = plans or {}
    if "annotations" in metadata:
        problems.append("legacy 'annotations' key is present; use footnotes and footnote_bindings")
    footnotes = metadata.get("footnotes")
    bindings = metadata.get("footnote_bindings")
    table_notes = metadata.get("table_notes")
    if not isinstance(footnotes, list) or not isinstance(bindings, list) or not isinstance(table_notes, list):
        return problems + ["footnotes, footnote_bindings, and table_notes must all be lists"]

    defined: set[tuple[str, str, object, str]] = set()
    by_text: Counter = Counter()
    for item in footnotes:
        source = item.get("source", {})
        key = (source.get("file"), source.get("sheet"), source.get("row"), item.get("marker"))
        if key in defined:
            problems.append(f"footnote {item.get('marker')!r} at row {source.get('row')} is listed twice")
        defined.add(key)
        by_text[(source.get("file"), source.get("sheet"), item.get("marker"), item.get("text"))] += 1
    for (file, sheet, marker, _), count in by_text.items():
        if count > 1:
            problems.append(f"footnote {marker!r} on {file} / {sheet} is defined {count} times with the same text")

    seen_bindings: set[tuple] = set()
    for item in bindings:
        source = item.get("source", {})
        key = (
            source.get("file"),
            source.get("sheet"),
            source.get("row"),
            source.get("column"),
            item.get("marker"),
            item.get("category_path"),
        )
        if key in seen_bindings:
            problems.append(f"footnote binding {item.get('marker')!r} -> {item.get('category_path')!r} is listed twice")
        seen_bindings.add(key)
        footnote_key = (source.get("file"), source.get("sheet"), item.get("footnote_row"), item.get("marker"))
        if footnote_key not in defined:
            problems.append(
                f"footnote binding {item.get('marker')!r} at row {source.get('row')} has no footnote definition"
            )
        if not item.get("category_path"):
            problems.append(f"footnote binding {item.get('marker')!r} has no category_path")

    note_texts = {
        (item.get("source", {}).get("file"), item.get("source", {}).get("sheet"), " ".join(str(item.get("text", "")).split()).casefold())
        for item in table_notes
    }
    for file in metadata.get("source_files", []) or []:
        for sheet in metadata.get("source_sheets", []) or []:
            plan = plans.get((file, sheet.strip()))
            for text in plan.table_notes if plan else ():
                if (file, sheet, " ".join(text.split()).casefold()) not in note_texts:
                    problems.append(f"configured table note is missing: {text[:60]!r}")
    return problems


def _sheet_inventory(workbook, name: str, plans: list[SheetPlan]) -> tuple[list[str], list[str]]:
    """Reconcile the workbook's own visible tabs with included and justified excluded sheets."""
    by_name = {plan.sheet.strip(): plan for plan in plans}
    errors: list[str] = []
    excluded: list[str] = []
    if len(by_name) != len(plans):
        errors.append(f"{name}: duplicate worksheet names in parse plans after trimming whitespace")
    tabs = {title.strip() for title in workbook.sheetnames}
    if len(tabs) != len(workbook.sheetnames):
        errors.append(f"{name}: ambiguous workbook tab names after trimming whitespace")
    for title in workbook.sheetnames:
        ws = workbook[title]
        if ws.sheet_state != "visible":
            continue
        plan = by_name.get(title.strip())
        source = f"{name} / {title!r}"
        if plan is None:
            errors.append(f"{source}: visible worksheet has no parse-plan entry")
        elif not plan.include:
            if not plan.exclusion_reason:
                errors.append(f"{source}: visible worksheet excluded without an exclusion_reason")
            elif plan.exclusion_reason == "blank" and any(
                value not in (None, "") for row in ws.iter_rows(values_only=True) for value in row
            ):
                errors.append(f"{source}: sheet marked blank contains values")
            else:
                excluded.append(f"{source}: {plan.exclusion_reason}")
    for plan in plans:
        if not plan.include and plan.sheet.strip() not in tabs:
            errors.append(f"{name} / {plan.sheet!r}: excluded sheet missing from workbook")
    return errors, excluded


def _render_report(results: list[VerificationResult], inventory_errors: list[str], excluded: list[str]) -> str:
    failures = sum(result.status == "FAIL" for result in results)
    passes = sum(result.status == "PASS" for result in results)
    direct = [result for result in results if result.mode == "direct source-cell"]
    lines = [
        "# Verification Report",
        "",
        "Generated by `python -m etl.validate`.",
        "",
        "## Summary",
        "",
        f"- Verification targets: {len(results)}",
        f"- Pass: {passes}",
        "- Exempt failures: 0",
        f"- Non-exempt failures: {failures + len(inventory_errors)}",
        f"- Worksheet inventory errors: {len(inventory_errors)}",
        f"- Visible worksheets excluded with a reason: {len(excluded)}",
        f"- Direct source cells checked: {sum(result.source_cells for result in direct):,}",
        f"- Direct values matched: {sum(result.matched_cells for result in direct):,}",
        "",
        "Every processed observation is compared with its source cell using an inventory built "
        "independently of `etl/transform.py`. Former parse-plan exemptions are included and must "
        "pass the same checks as every other target.",
        "",
        "## Worksheet Inventory",
        "",
        *(f"- **FAIL:** {error}" for error in inventory_errors),
        *(f"- Excluded: {source}" for source in excluded),
        "",
        "## Target Status",
        "",
        "| Target | Dataset | Source | Mode | Cells | Status | Notes |",
        "|---|---|---|---|---:|---|---|",
    ]
    for result in results:
        source = f"{result.plan.workbook} :: {result.plan.sheet}"
        note = "; ".join(result.error_details[:2] or result.notes) or "—"
        lines.append(
            f"| `{_target_name(result.plan)}` | `{result.plan.output_dataset}` | `{source}` | "
            f"{result.mode} | {result.source_cells} | **{result.status}** | {note} |"
        )

    lines.extend(["", "## Target Details", ""])
    for result in results:
        lines.extend(
            [
                f"### `{_target_name(result.plan)}`",
                "",
                f"- Dataset: `{result.plan.output_dataset}`",
                f"- Source: `{result.plan.workbook}` / `{result.plan.sheet}`",
                f"- Status: **{result.status}**",
                f"- Verification mode: {result.mode}",
            ]
        )
        if result.mode == "direct source-cell":
            lines.append(
                f"- Source cells: {result.source_cells}; processed rows: {result.processed_rows}; "
                f"matched values: {result.matched_cells}; missing: {result.missing_cells}; "
                f"duplicate: {result.duplicate_cells}; unexpected: {result.unexpected_cells}; "
                f"invalid rows: {result.invalid_rows}"
            )
        if result.notes:
            lines.append(f"- Notes: {'; '.join(result.notes)}")
        if result.error_details:
            lines.append(f"- Errors: {'; '.join(result.error_details)}")
        if result.comparisons:
            lines.extend(
                [
                    "",
                    "| Fiscal Year | Source Total | Processed Total | Absolute Diff | Relative Diff | Result |",
                    "|---|---:|---:|---:|---:|---|",
                ]
            )
            for comparison in result.comparisons:
                relative = "n/a" if comparison.relative_diff is None else f"{comparison.relative_diff * 100:.6f}%"
                lines.append(
                    f"| {comparison.fiscal_year} | {comparison.source_total:.6f} | "
                    f"{comparison.processed_total:.6f} | {comparison.absolute_diff:.6f} | {relative} | "
                    f"{'PASS' if comparison.passed else 'FAIL'} |"
                )
        lines.append("")
    return "\n".join(lines) + "\n"


def run_verification(
    parse_plan_path: Path = PARSE_PLANS_DIR,
    input_dir: Path = RAW_DIR,
    processed_dir: Path = PROCESSED_DIR,
    report_path: Path = VERIFICATION_REPORT,
) -> int:
    try:
        plans = load_sheet_plans(parse_plan_path)
    except ParsePlanError as exc:
        print(f"Verification failed: {exc}")
        return 1
    dataset_cache: dict[str, tuple[list[dict[str, str]], list[str]]] = {}
    results: list[VerificationResult] = []
    inventory_errors: list[str] = []
    excluded: list[str] = []
    plans_by_workbook: dict[str, list[SheetPlan]] = {}
    for plan in plans:
        plans_by_workbook.setdefault(plan.workbook, []).append(plan)

    if parse_plan_path.resolve() == PARSE_PLANS_DIR.resolve():
        for path in sorted(input_dir.glob("*.xlsx")):
            if path.name not in plans_by_workbook:
                inventory_errors.append(f"{path.name}: workbook has no parse-plan entry")
    for workbook_name, workbook_plans in plans_by_workbook.items():
        workbook_path = input_dir / workbook_name
        if not workbook_path.exists():
            included = [p for p in workbook_plans if p.include]
            if included:
                results.extend(_missing_result(p, f"workbook missing: {workbook_name}") for p in included)
            else:
                inventory_errors.append(f"{workbook_name}: workbook listed in parse plans is missing")
            continue
        workbook = load_workbook(workbook_path, data_only=True, rich_text=True)
        try:
            errors, reasons = _sheet_inventory(workbook, workbook_name, workbook_plans)
            inventory_errors.extend(errors)
            excluded.extend(reasons)
            for plan in workbook_plans:
                if not plan.include:
                    continue
                actual_sheet = next(
                    (name for name in workbook.sheetnames if name.strip() == plan.sheet.strip()),
                    None,
                )
                if actual_sheet is None:
                    results.append(_missing_result(plan, f"sheet missing: {plan.sheet}"))
                    continue
                if workbook[actual_sheet].sheet_state != "visible":
                    results.append(_missing_result(plan, f"sheet is hidden in the source workbook: {plan.sheet}"))
                    continue
                if plan.output_dataset not in dataset_cache:
                    output_path = get_output_path(
                        processed_dir,
                        workbook=plan.workbook,
                        output_dataset=plan.output_dataset,
                    )
                    dataset_cache[plan.output_dataset] = _read_dataset(output_path)
                rows, fieldnames = dataset_cache[plan.output_dataset]
                if not fieldnames:
                    results.append(_missing_result(plan, f"processed CSV missing: {plan.output_dataset}.csv"))
                    continue
                if not {"source_row", "source_column"}.issubset(fieldnames):
                    results.append(_missing_result(plan, "processed CSV lacks source_row/source_column lineage"))
                    continue
                worksheet, rich_values = _flattened_sheet(workbook, actual_sheet)
                results.append(_direct_result(plan, worksheet, rich_values, rows, fieldnames))
        finally:
            workbook.close()

    report_path.parent.mkdir(parents=True, exist_ok=True)
    report_path.write_text(_render_report(results, inventory_errors, excluded), encoding="utf-8")
    failures = sum(result.status == "FAIL" for result in results) + len(inventory_errors)
    print(
        "Verification complete. "
        f"targets={len(results)}, pass={sum(result.status == 'PASS' for result in results)}, "
        f"failures={failures}, report={report_path}"
    )
    return 1 if failures else 0


def parse_args() -> argparse.Namespace:
    parser = argparse.ArgumentParser(description="Verify processed CBO CSV rows against exact source cells.")
    parser.add_argument("--parse-plan", type=Path, default=PARSE_PLANS_DIR)
    parser.add_argument("--input-dir", type=Path, default=RAW_DIR)
    parser.add_argument("--processed-dir", type=Path, default=PROCESSED_DIR)
    parser.add_argument("--report", type=Path, default=VERIFICATION_REPORT)
    return parser.parse_args()


def main() -> int:
    args = parse_args()
    return run_verification(args.parse_plan, args.input_dir, args.processed_dir, args.report)


if __name__ == "__main__":
    raise SystemExit(main())
