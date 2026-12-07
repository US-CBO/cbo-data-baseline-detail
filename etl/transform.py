from __future__ import annotations

import argparse
import csv
import datetime
import re
import sys
import weakref
from collections import defaultdict
from decimal import Decimal
from pathlib import Path

if sys.path:
    script_dir = Path(__file__).resolve().parent
    if Path(sys.path[0]).resolve() == script_dir:
        sys.path[0] = str(script_dir.parent)

from dataclasses import dataclass, replace

from openpyxl import load_workbook

from etl.annotations import clear_hidden_cells, flatten_rich_text, is_hidden_sheet, mark_plain_label_markers
from etl.config import (
    DATASETS_BY_PROGRAM_ID,
    PARSE_PLANS_DIR,
    SheetPlan,
    get_output_path,
    load_sheet_plans,
)
from etl.datasets.usda import HIERARCHY_COLUMNS as USDA_HIERARCHY_COLUMNS
from etl.datasets.usda import split_hierarchy as _usda_hierarchy

YEAR_RE = re.compile(r"(19|20)\d{2}")
NUMBER_RE = re.compile(r"^\(?[$]?\s*[-+]?\d[\d,]*(?:\.\d+)?\)?$")
# Strict pattern for fiscal-year column header cells.  The year must be the
# primary content: allows an optional "FY"/"fiscal year" prefix and a short
# trailing qualifier (e.g. "actual", "est.", "projected"), but rejects
# publication-date strings such as "February 2021" or "2021 to 2031".
YEAR_LABEL_RE = re.compile(
    r"^\s*(?:fy\s*|f\.y\.\s*|fiscal\s+year\s*|actual,?\s*)?((19|20)\d{2})"
    # A single footnote letter or an asterisk note may follow the year, as in
    # "2025a" or "Actual, 2023*".
    r"(?:[a-z](?=\s*$)|\*{1,3})?"
    r"(?:\s*(?:actual|est(?:imate[ds]?)?\.?|proj(?:ect(?:ed|ion)?)?\.?|baseline))?"
    r"\s*$",
    re.IGNORECASE,
)
SHORT_YEAR_RANGE_RE = re.compile(
    r"^\s*((?:19|20)\d{2})\s*[-–—]\s*((?:19|20)?\d{2})\s*$",
    re.IGNORECASE,
)
MONTH_YEAR_RE = re.compile(
    r"(?:january|february|march|april|may|june|july|august|september|october|november|december)\s+\d{4}",
    re.IGNORECASE,
)
PERIOD_DECLARATION_RE = re.compile(
    r"\b(calendar|fiscal|award|school)\s+year\s+((?:19|20)\d{2})"
    r"(?:\s*[-–—]\s*((?:19|20)?\d{2}))?\b",
    re.IGNORECASE,
)
# Section labels that announce the period basis for the rows that follow, such
# as "Billions of dollars, by fiscal year", "By calendar year", or
# "Beneficiaries on December 31 (Thousands of people)".  CBO worksheets mix
# fiscal-year budget panels with calendar-year participation and assumption
# panels on a single sheet, so the basis has to be tracked row by row rather
# than taken from the parse plan alone.
PERIOD_BASIS_PATTERNS: tuple[tuple[re.Pattern[str], str], ...] = (
    (
        re.compile(
            r"\b(?:by|per|in)\s+calendar\s+years?\b|\bcalendar[\s-]year\s+basis\b"
            r"|\b(?:on|as\s+of)\s+december\s+31\b",
            re.IGNORECASE,
        ),
        "calendar_year",
    ),
    (
        re.compile(
            r"\b(?:by|per|in)\s+fiscal\s+years?\b|\bfiscal[\s-]year\s+basis\b"
            r"|\b(?:on|as\s+of)\s+september\s+30\b",
            re.IGNORECASE,
        ),
        "fiscal_year",
    ),
    # USDA supply-and-use panels print the basis alone in a title-row cell:
    # "Marketing Year", "June-May Year", or "Fiscal Year".
    (re.compile(r"^\s*(?:marketing|june\s*[-–]\s*may)\s+year\s*$", re.IGNORECASE), "marketing_year"),
    (re.compile(r"^\s*fiscal\s+year\s*$", re.IGNORECASE), "fiscal_year"),
    (re.compile(r"^\s*calendar\s+year\s*$", re.IGNORECASE), "calendar_year"),
    (re.compile(r"\b(?:by|per|in)\s+award\s+years?\b", re.IGNORECASE), "award_year"),
    (re.compile(r"\b(?:by|per|in)\s+school\s+years?\b", re.IGNORECASE), "school_year"),
)
# A cell whose entire content is a bare period declaration describes the rows
# beneath it; it is not a level of the category hierarchy.
PERIOD_BASIS_LINE_RE = re.compile(
    r"^\s*(?:(?:by|per|in)\s+)?(?:calendar|fiscal|award|school|marketing|june\s*[-–]\s*may)\s+years?\s*[,.;:]?\s*$",
    re.IGNORECASE,
)
# Source cells that stand in for a value CBO chose not to print.  An asterisk
# run is a magnitude marker ("* = between zero and $500 million") and a lone
# letter is a footnote reference (for example "c" on a trust-fund balance after
# exhaustion).  Both mark an observation that exists in the source table, so
# they are emitted with a blank value rather than dropped.
ASTERISK_MARKER_RE = re.compile(r"^\s*(\*{1,3})\s*$")
FOOTNOTE_MARKER_RE = re.compile(r"^\s*\(?([a-z])\)?\s*$")
# Cells printed where a value would go to say none is reported: "n.a.",
# "n.a", or a dash run ("---", "–", "—").  They are emitted with a blank
# value, the source text as the marker, and value_status "not_reported".
NOT_REPORTED_MARKER_RE = re.compile(r"^\s*(?:n\.?\s*a\.?|[-\u2013\u2014]{1,3})\s*$", re.IGNORECASE)
# "* = between zero and $500 million; ** = fewer than 500 people"
LEGEND_ENTRY_RE = re.compile(r"(\*{1,3}|n\.a\.)\s*=\s*([^;]+)", re.IGNORECASE)
NOT_AVAILABLE_RE = re.compile(r"^\s*n\.?\s*a\.?\s*$", re.IGNORECASE)
TEXT_MONTH_RE = re.compile(r"^\s*(\d{1,2})\s*/\s*((?:19|20)\d{2})\s*$")
VALUE_STATUSES = ("reported", "source_marker", "not_reported")
# "c.  After exhaustion, the balance ... is not shown in this table."
FOOTNOTE_DEFINITION_RE = re.compile(r"^\s*([a-z])\s*[.)\]:]\s*(.*)$", re.IGNORECASE)
# Unit recorded for month-valued rows such as "First Month for Which COLA Is
# Effective", which CBO formats as m/yyyy.  The year is already carried by the
# observation's period, so the value is the month number alone.
MONTH_UNIT = "Month of year"
# Full retirement ages between 66 and 67 are printed across two rows, "66 and"
# above "4 months".  The pair is one observation, recorded in years.
AGE_WHOLE_RE = re.compile(r"^\s*(\d{2})\s+and\s*$", re.IGNORECASE)
AGE_MONTHS_RE = re.compile(r"^\s*(\d{1,2})\s+months?\s*$", re.IGNORECASE)
AGE_UNIT = "Years of age"
# Columns to the right of the planned annual-year block that may carry
# cumulative period headers such as "2027-2031" or a stacked "2027-" / "2031".
MAX_LEADING_PERIOD_COLUMNS = 2
GROWTH_PERIOD_TYPE = "average_annual_growth"
PERIOD_AVERAGE_TYPE = "period_average"
MAX_TRAILING_PERIOD_COLUMNS = 6
# An aggregate row is only inferred from arithmetic when at least this many
# source periods agree, which makes a coincidental match implausible.
MIN_AGGREGATE_MATCH_PERIODS = 3
# Longest run of component rows a single published sum is assumed to cover.
# CBO tables break long lists into subtotals well before this, and the bound
# keeps the search linear in the height of the worksheet.
MAX_AGGREGATE_COMPONENTS = 25
# Depth of nested subtotals resolved before the search gives up.  Published
# tables nest a few levels at most.
MAX_AGGREGATE_LEVELS = 6
# Units whose values do not add up across categories.  A price, a rate, an
# average or a per-capita amount can satisfy an arithmetic identity without
# being an aggregate at all: USDA's "All Milk Price" equals its feed cost plus
# its margin, but it is not the total of them.
NON_ADDITIVE_UNIT_RE = re.compile(
    r"\bper\b|percent|\brate\b|\bshare\b|^dollars$|^month of year$|^unknown$",
    re.IGNORECASE,
)
# Unit-declaration detection: section headers that announce the unit for the
# rows that follow.  CBO workbooks often contain multiple sub-sections per
# sheet (e.g. budget in "Billions of dollars" followed by enrollment in
# "Millions of people" followed by per-enrollee figures in "Dollars").  These
# patterns match either a standalone unit line or a unit inside a parenthetical
# at the end of a section header (with an optional trailing footnote letter).
_UNIT_PHRASE = (
    r"(?:billions?|millions?|thousands?|trillions?|hundreds?)\s+of\s+(?:of\s+)?"
    r"(?:dollars?|people|beneficiaries|enrollees|recipients|households|"
    r"borrowers|loans|workers|cases|claims|jobs|hours|units|barrels|tons|"
    r"adults|children|students|veterans|survivors|participants|families|awards|"
    r"pounds|head|bushels|acres|hundredweight|(?:480[- ]lb\s+)?bales)"
    r"|(?:bushels|pounds|tons|bales|hundredweight|cents)\s+per\s+\w+"  # "Bushels per Acre"
    r"|dollars\s+per\s+\w+(?:\s+\w+)?"  # "Dollars per enrollee", "Dollars per recipient"
    r"|percent(?:age)?(?:\s+of\s+\w+(?:\s+\w+)?)?"
    r"|number\s+of\s+\w+(?:\s+\w+)?"
    r"|(?:billions?|millions?|thousands?|trillions?)"  # standalone quantity, e.g. "(Thousands)"
)
UNIT_LINE_RE = re.compile(
    rf"^\s*(?:\(\s*)?({_UNIT_PHRASE})\b[^()]*(?:\([^()]*\)\s*)?$",
    re.IGNORECASE,
)
# Comma-qualified suffix (e.g. ", calendar year 2018") is consumed but NOT
# captured so the group returns only the clean unit phrase.
UNIT_PAREN_RE = re.compile(
    rf"\(\s*(?:outlays\s+in\s+)?({_UNIT_PHRASE})\s*(?:,\s*[^()]+?)?\s*\)\s*[a-z]?\s*\**\s*$",
    re.IGNORECASE,
)
# A unit given as the last clause of a descriptive parenthetical:
# "Enrollment (Average monthly enrollment during fiscal year, millions of people)".
UNIT_TRAILING_CLAUSE_RE = re.compile(
    rf"\([^()]*,\s*({_UNIT_PHRASE})\s*\)\s*[a-z]?\s*\**\s*$",
    re.IGNORECASE,
)
# Physical and count measures stated in a row label's parenthetical:
# "Average Duration (Weeks)", "Capitation Payments (Number per year)",
# "Yield (Pounds/cow)", "Production (Billion pounds, milkfat basis)",
# "Cows (Million head)", "Yield (lb/acre)".
MEASURE_PAREN_RE = re.compile(
    r"\(\s*("
    r"weeks|months|number\s+per\s+\w+"
    r"|(?:billions?|millions?|thousands?)\s+(?:of\s+)?(?:pounds|head|bushels|acres|tons|bales|hundredweight|cwt)"
    r"|(?:lbs?\.?|pounds|bushels|tons|cwt)\s*(?:/|per)\s*(?:acre|cow|head|animal)"
    r")\s*(?:,\s*[^()]+?)?\s*\)\s*[a-z]?\s*\**\s*$",
    re.IGNORECASE,
)
# A bare physical measure on a unit line, e.g. "Acres" beside "Acreage".
MEASURE_LINE_RE = re.compile(
    r"^\s*\(?\s*(acres|bushels|pounds|head|hundredweight|bales|tons)\s*\)?\s*$", re.IGNORECASE
)
# Standalone "Dollars" or "(Dollars)" with optional footnote marker.
DOLLARS_LINE_RE = re.compile(
    r"^\s*\(?\s*dollars\s*\)?\s*[a-z]?\s*(?:,\s*by\s+[\w\- ]*year\s*[a-z]?)?\s*$", re.IGNORECASE
)
DOLLARS_PAREN_RE = re.compile(r"\(\s*dollars\s*\)\s*[a-z]?\s*$", re.IGNORECASE)
# Per-capita qualifiers that differentiate "Dollars per enrollee" from plain
# "Dollars". Matches the noun that follows "per" in section headers like
# "Average Federal Spending per Enrollee (Dollars)" or
# "Cost per Beneficiary (Dollars)".
_PER_QUALIFIER_RE = re.compile(
    r"\bper\s+(enrollee|beneficiar(?:y|ies)|participant|recipient|person|worker|capita)\b",
    re.IGNORECASE,
)
# Maximum rows to scan beyond the declared header when searching for year labels.
MAX_YEAR_SCAN_ROWS = 30
# When parse-plan year_columns are absent, scan only a bounded number of leading
# columns. CBO fiscal-year tables are left-aligned and this avoids O(max_column)
# scans on very wide worksheets.
MAX_INFERRED_YEAR_COLUMNS = 30
HEALTH_KEYWORDS = ("health", "medicare", "medicaid", "chip")
INCOME_SECURITY_KEYWORDS = (
    "child_support",
    "childsupport",
    "csec",
    "foster_care",
    "fostercare",
    "military_retirement",
    "militaryretirement",
    "snap",
    "social_security",
    "socialsecurity",
    "ssi",
    "student_loan",
    "studentloan",
    "tanf",
    "unemployment",
)
SLICE_KEYWORDS = {
    "health": HEALTH_KEYWORDS,
    "income-security": INCOME_SECURITY_KEYWORDS,
}
SLICE_CHOICES = ("health", "income-security", "remaining-programs", "all")
# Source workbooks contain useful historical actuals well before the baseline
# publication year.  The bounds are deliberately broad and are used only for
# recognizing year headers, not for deciding which observations deserve to be
# retained.
PLAUSIBLE_YEAR_MIN = 1900
PLAUSIBLE_YEAR_MAX = 2100

OUTPUT_COLUMNS = [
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
]
_CATEGORY_PATH_INDEX = OUTPUT_COLUMNS.index("category_path") + 1
USDA_OUTPUT_COLUMNS = (
    OUTPUT_COLUMNS[:_CATEGORY_PATH_INDEX]
    + USDA_HIERARCHY_COLUMNS
    + OUTPUT_COLUMNS[_CATEGORY_PATH_INDEX:]
)


CANONICAL_PROGRAMS = {
    program_id: dataset.title
    for program_id, dataset in DATASETS_BY_PROGRAM_ID.items()
}


@dataclass(frozen=True)
class PeriodColumn:
    column: int
    period_type: str
    start_year: int | None
    end_year: int | None
    label: str


@dataclass(frozen=True)
class PeriodBlock:
    header_row: int
    periods: tuple[PeriodColumn, ...]


_SHEET_WIDTHS: "weakref.WeakKeyDictionary" = weakref.WeakKeyDictionary()


def _sheet_width(worksheet) -> int:
    """Return a worksheet's column count, caching openpyxl's ``max_column``.

    ``Worksheet.max_column`` recomputes itself by scanning every instantiated
    cell.  The sheets here are walked row by row several times over, so reading
    it once per worksheet rather than once per row is the difference between
    seconds and minutes.
    """

    width = _SHEET_WIDTHS.get(worksheet)
    if width is None:
        width = worksheet.max_column
        _SHEET_WIDTHS[worksheet] = width
    return width


def _to_text(value: object) -> str:
    if value is None:
        return ""
    # Excel labels frequently contain embedded line breaks and alignment-only
    # whitespace. Collapse them so each CSV observation remains a physical row.
    return " ".join(str(value).split())


def _parse_number(value: object) -> float | None:
    if value is None:
        return None
    if isinstance(value, (int, float)):
        return float(value)
    text = _to_text(value)
    if not text:
        return None
    if not NUMBER_RE.match(text):
        return None
    normalized = text.replace("$", "").replace(",", "").replace(" ", "")
    negative = normalized.startswith("(") and normalized.endswith(")")
    normalized = normalized.strip("()")
    parsed = float(normalized)
    return -parsed if negative else parsed


def _is_total(category: str) -> bool:
    """Return whether a label or path names a total.

    A title that lists totals among other things, such as "Discretionary,
    Mandatory, and Total Program Costs", is not itself a total.
    """

    return any(_names_total(part) for part in category.split(" / "))


SECTION_HEADING_RE = re.compile(r"^[A-Z][A-Z ,&-]+$")


# "All New Loans", "All Disabled Workers": a group covering every category
# listed beside it.  "All Milk Price" and "All other ..." are not.
ALL_GROUP_RE = re.compile(r"^all\s+(?!other\b)(?:[\w-]+\s+)*[\w-]*s$", re.IGNORECASE)


def _names_total(label: str) -> bool:
    lowered = re.sub(r"\(\s*percent(?:age)? of total [^()]+\)", "", label.lower())
    if ALL_GROUP_RE.match(lowered.strip()):
        return True
    return "total" in lowered and not re.search(r"\band\s+total\b", lowered)


def _demote_container_totals(
    records: list[dict], keep_rows: set[int], components_by_row: dict[int, list[int]]
) -> None:
    """Clear ``is_total`` on rows that only sit beneath a container heading.

    A row under "Total Spending for Pell Grants" reports that total, so it
    inherits the flag from the heading.  Three kinds of heading are only
    containers, and their rows keep their own status:

    * the table title, followed by an all-caps section such as "BUDGET
      INFORMATION" ("Total Direct Student Loan Program Volume");
    * a summary block titled "... Totals" whose rows add up to one another
      (under "Medicare Totals", Gross Outlays sums the Mandatory and
      Discretionary Outlays rows beside it);
    * a top-level panel that prints its own "Total" row ("Total Outlays From
      the MERHCF" over TRICARE for Life, USFHP, and Total).
    """

    parent_by_row = {record["source_row"]: tuple(_parent_parts(record)) for record in records}
    summing = {
        parent_by_row[row]
        for row, components in components_by_row.items()
        if row in parent_by_row
        and any(parent_by_row.get(item) == parent_by_row[row] for item in components)
    }
    paths = {tuple(record["category_path"].split(" / ")) for record in records}
    with_total_child = {path[:-1] for path in paths if len(path) > 1 and _names_total(path[-1])}

    def container(parts: list[str], index: int) -> bool:
        heading = tuple(parts[: index + 1])
        if index == 0:
            return SECTION_HEADING_RE.match(parts[1]) is not None or heading in with_total_child
        return bool(re.search(r"\btotals\b", parts[index], re.IGNORECASE)) and heading in summing

    for record in records:
        if record["is_total"] != "true" or record["source_row"] in keep_rows:
            continue
        parts = record["category_path"].split(" / ")
        if _names_total(parts[-1]):
            continue
        inherited = any(
            _names_total(parts[index]) and not container(parts, index) for index in range(len(parts) - 1)
        )
        if not inherited:
            record["is_total"] = "false"


def _row_period_basis(text_cells: list[tuple[int, str]]) -> str:
    """Return the period basis a row declares for the rows beneath it.

    Returns an empty string when the row makes no declaration.  The last
    declaration on the row wins, matching how :func:`_row_unit` resolves a row
    that names more than one unit.
    """

    detected = ""
    for _, cell_text in text_cells:
        for pattern, basis in PERIOD_BASIS_PATTERNS:
            if pattern.search(cell_text):
                detected = basis
                break
    return detected


def _row_has_number(worksheet, row: int, columns: tuple[int, ...]) -> bool:
    return any(
        _parse_number(worksheet.cell(row=row, column=column).value) is not None
        for column in columns
    )


def _marker_definitions(worksheet) -> dict[str, str]:
    """Return the worksheet's legend entries and footnote definitions by marker.

    Two source conventions are recognized.  A legend line defines magnitude
    markers inline (``"* = between zero and $500 million"``).  A footnote block
    defines a lettered marker on its own row, optionally wrapping onto the rows
    that follow (``"c."`` followed by the note text).
    """

    definitions: dict[str, str] = {}
    limit = min(_sheet_width(worksheet), 80)
    pending_marker = ""
    pending_parts: list[str] = []

    def flush() -> None:
        nonlocal pending_marker, pending_parts
        if pending_marker and pending_parts:
            definitions.setdefault(pending_marker, " ".join(pending_parts).strip())
        pending_marker = ""
        pending_parts = []

    for row in range(1, worksheet.max_row + 1):
        text_cells = _row_text_cells(worksheet, row)
        if not text_cells:
            flush()
            continue
        if _row_has_number(worksheet, row, tuple(range(1, limit + 1))):
            flush()
            continue

        for _, cell_text in text_cells:
            for match in LEGEND_ENTRY_RE.finditer(cell_text):
                definitions.setdefault(match.group(1).lower(), match.group(2).strip().strip(".").strip())

        first_text = text_cells[0][1]
        start = FOOTNOTE_DEFINITION_RE.match(first_text)
        if start:
            flush()
            pending_marker = start.group(1).lower()
            remainder = " ".join(
                part for part in (start.group(2).strip(), *(cell for _, cell in text_cells[1:]))
                if part
            )
            pending_parts = [remainder] if remainder else []
            continue
        if pending_marker:
            pending_parts.append(" ".join(cell for _, cell in text_cells))

    flush()
    return definitions


def _marker_for_cell(value: object, definitions: dict[str, str]) -> tuple[str, str] | None:
    """Return the ``(marker, note)`` a non-numeric value cell stands for.

    Asterisk runs, lone letters (bare or parenthesized, as in "(k)"), and
    not-reported placeholders ("n.a.", dash runs) are all unambiguous in a
    period column: the source prints them where a number would go.  A letter the worksheet
    never defines is still retained, with an empty note, so the observation is
    not silently dropped.
    """

    if not isinstance(value, str):
        return None
    cell_text = _to_text(value)
    if not cell_text:
        return None
    asterisks = ASTERISK_MARKER_RE.match(cell_text)
    if asterisks:
        marker = asterisks.group(1)
        return marker, definitions.get(marker, "")
    letter = FOOTNOTE_MARKER_RE.match(cell_text)
    if letter:
        marker = letter.group(1).lower()
        return marker, definitions.get(marker, "")
    if NOT_REPORTED_MARKER_RE.match(cell_text):
        note = definitions.get("n.a.", "") if NOT_AVAILABLE_RE.match(cell_text) else ""
        return cell_text, note
    return None


def _month_of_year(value: object, period_end_year: int | None) -> int | None:
    """Return the month number a date-valued source cell represents.

    A handful of CBO rows publish a month rather than a quantity, either as an
    Excel date or as ``m/yyyy`` text.  Only the month is recorded, because the
    year is already carried by the observation's period.  A cell whose year
    disagrees with its own column is left alone rather than guessed at.
    """

    if isinstance(value, str):
        match = TEXT_MONTH_RE.match(value)
        if not match or not 1 <= int(match.group(1)) <= 12:
            return None
        month, year = int(match.group(1)), int(match.group(2))
    elif isinstance(value, bool) or not isinstance(value, (datetime.datetime, datetime.date)):
        return None
    else:
        month, year = value.month, value.year
    if period_end_year is not None and year != period_end_year:
        return None
    return month


def _age_in_years(worksheet, row: int, column: int) -> float | None:
    """Return the age a split "66 and" / "4 months" cell pair represents."""

    whole = AGE_WHOLE_RE.match(_to_text(worksheet.cell(row=row, column=column).value))
    if not whole:
        return None
    months = AGE_MONTHS_RE.match(_to_text(worksheet.cell(row=row + 1, column=column).value))
    if not months or not 0 <= int(months.group(1)) <= 11:
        return None
    return round(int(whole.group(1)) + int(months.group(1)) / 12, 4)


def _cell_observation(
    worksheet,
    row: int,
    period: PeriodColumn,
    marker_definitions: dict[str, str],
) -> tuple[float | None, str, str, str] | None:
    """Return ``(value, marker, note, unit_override)`` for one source cell.

    Returns ``None`` when the cell holds no observation at all.  A cell can
    carry a parsed number, a month, or a marker standing in for a value the
    source chose not to print (including "n.a." and dash placeholders).
    """

    cell_value = worksheet.cell(row=row, column=period.column).value
    number = _parse_number(cell_value)
    if number is not None:
        return number, "", "", "Percent" if period.period_type == GROWTH_PERIOD_TYPE else ""
    month = _month_of_year(cell_value, period.end_year)
    if month is not None:
        return float(month), "", "", MONTH_UNIT
    age = _age_in_years(worksheet, row, period.column)
    if age is not None:
        return age, "", "", AGE_UNIT
    marker = _marker_for_cell(cell_value, marker_definitions)
    if marker is not None:
        return None, marker[0], marker[1], ""
    return None


def _decimals(value: float) -> int:
    """Return how many decimal places a value is printed with."""

    rendered = repr(float(value))
    if "e" in rendered or "E" in rendered:
        return 0
    return min(len(rendered.partition(".")[2].rstrip("0")), 4)


_ABSENT = object()


class _RunningSum:
    """Accumulate one period's component values against a candidate total.

    Component runs are tested by extending them one row at a time, so each
    period keeps a running sum rather than being re-added for every candidate
    run.  The tolerance is derived from how the source prints its numbers,
    because CBO rounds each published figure independently and notes that
    components may not sum to totals.
    """

    __slots__ = ("target", "span", "total", "present", "suppressed", "absent", "decimals")

    def __init__(self, target: float, span: int) -> None:
        self.target = target
        self.span = max(span, 1)
        self.total = 0.0
        self.present = 0
        self.suppressed = 0
        self.absent = False
        self.decimals = _decimals(target)

    def add(self, part: object) -> bool:
        """Fold one component value in; return whether it was nonzero."""

        if part is _ABSENT:
            self.absent = True
            return False
        if part is None:
            self.suppressed += 1
            return False
        self.total += part
        self.present += 1
        self.decimals = max(self.decimals, _decimals(part))
        return part != 0.0

    @property
    def comparable(self) -> bool:
        return not self.absent and self.present > 0

    def matches(self, components: int) -> bool:
        granularity = 10.0**-self.decimals
        # A cumulative column adds one independently rounded figure per year it
        # spans, so its rounding slack grows with the length of the period.
        tolerance = self.span * (
            0.5 * granularity * (components + 1) + granularity * self.suppressed
        )
        # That slack is a worst case in which every component rounds the same
        # way.  Cap it against the size of the figure being matched, so small
        # published integers are not declared a sum by coincidence.
        tolerance = min(tolerance, max(0.5 * granularity, 0.10 * abs(self.target)))
        return abs(self.total - self.target) <= tolerance + 1e-9


def _matching_component_run(
    level: list[int],
    index: int,
    series: dict[int, dict[str, float | None]],
    spans: dict[str, int],
) -> list[int] | None:
    """Return the neighbouring rows that *level[index]* aggregates, if any.

    Only contiguous runs that end immediately above or begin immediately below
    the candidate are considered, shortest first, because that is how CBO
    tables place a summary line relative to its components.  Every component
    must contribute a nonzero value somewhere, which rules out the degenerate
    case of a row matching a neighbour plus a column of zeros.
    """

    candidate = series[level[index]]
    numeric_labels = [label for label, value in candidate.items() if value is not None]
    if len(numeric_labels) < MIN_AGGREGATE_MATCH_PERIODS:
        return None

    for step in (-1, 1):
        running = {
            label: _RunningSum(candidate[label], spans.get(label, 1))
            for label in numeric_labels
        }
        run: list[int] = []
        solo_equal: list[bool] = []
        position = index + step
        while 0 <= position < len(level) and len(run) < MAX_AGGREGATE_COMPONENTS:
            component = series[level[position]]
            contributed = False
            alone = True
            for label, state in running.items():
                part = component.get(label, _ABSENT)
                if state.add(part):
                    contributed = True
                if part is _ABSENT or part is None:
                    continue
                if abs(part - state.target) > 10.0**-state.decimals + 1e-9:
                    alone = False
            if not contributed:
                break
            run.append(level[position])
            solo_equal.append(alone)
            position += step
            if len(run) < 2:
                continue
            compared = 0
            for state in running.values():
                if not state.comparable:
                    continue
                if not state.matches(len(run)):
                    compared = -1
                    break
                compared += 1
            if (
                compared >= MIN_AGGREGATE_MATCH_PERIODS
                and compared * 2 >= len(numeric_labels)
                and not any(solo_equal)
            ):
                return sorted(run)
    return None


def _detect_aggregate_rows(
    series: dict[int, dict[str, float | None]],
    explicit_totals: set[int],
    spans: dict[str, int],
) -> tuple[set[int], dict[int, list[int]]]:
    """Return the rows of one measure series that are arithmetic aggregates.

    Detection runs level by level.  Innermost subtotals are resolved first;
    their components then drop out of consideration so that a grand total can
    be recognized as the sum of the subtotals rather than double-counting the
    detail beneath them.
    """

    ordered = sorted(series)
    detected: set[int] = set()
    components_by_row: dict[int, list[int]] = {}
    for _ in range(MAX_AGGREGATE_LEVELS):
        covered = {row for rows in components_by_row.values() for row in rows}
        level = [row for row in ordered if row not in covered]
        # Resolve the rows the source labels as totals before the rest.  A
        # detail row can otherwise be matched against the very total that
        # contains it, rearranging "total = a + b" into "a = b + total".
        order = sorted(
            range(len(level)), key=lambda position: level[position] not in explicit_totals
        )
        changed = False
        for index in order:
            row = level[index]
            if row in components_by_row or row in covered:
                continue
            run = _matching_component_run(level, index, series, spans)
            if run is None:
                continue
            components_by_row[row] = run
            covered.update(run)
            if row not in explicit_totals:
                detected.add(row)
            changed = True
        if not changed:
            break
    return detected, components_by_row


def _apply_aggregate_flags(
    records: list[dict],
    leaf_depths: dict[int, tuple] | None = None,
    closing_rows: set[int] = frozenset(),
) -> None:
    """Flag aggregate rows whose label does not contain the word "total".

    CBO frequently presents a sum under a descriptive name, such as PBGC's
    "Gross Outlays" or Social Security's "Estimated Outlays for Benefits".
    Those rows are identified from the data: a row is an aggregate when its
    values reproduce the sum of a contiguous run of neighbouring rows in the
    same measure series across the periods they share.
    """

    series_by_unit: dict[str, dict[int, dict[str, float | None]]] = defaultdict(dict)
    explicit_totals: set[int] = set()
    spans: dict[str, int] = {}
    for record in records:
        value = record["value"]
        if value in (None, "") and NOT_REPORTED_MARKER_RE.match(record["value_marker"] or ""):
            # A dash or "n.a." placeholder says nothing about whether the row
            # sums its neighbours.
            continue
        periods = series_by_unit[record["unit"]].setdefault(record["source_row"], {})
        periods[record["period_label"]] = value if isinstance(value, (int, float)) else None
        start_year, end_year = record["period_start_year"], record["period_end_year"]
        if isinstance(start_year, int) and isinstance(end_year, int):
            spans[record["period_label"]] = end_year - start_year + 1
        if record["is_total"] == "true":
            explicit_totals.add(record["source_row"])

    detected: set[int] = set()
    components_by_row: dict[int, list[int]] = {}
    for unit, series in series_by_unit.items():
        if NON_ADDITIVE_UNIT_RE.search(unit.strip()):
            continue
        unit_detected, unit_components = _detect_aggregate_rows(series, explicit_totals, spans)
        detected |= unit_detected
        components_by_row.update(unit_components)
    _demote_container_totals(records, set(closing_rows) | set(components_by_row), components_by_row)
    for record in records:
        if record["source_row"] in detected:
            record["is_total"] = "true"
    _reparent_aggregates(records, components_by_row)
    if leaf_depths:
        _nest_indented_components(records, components_by_row, leaf_depths)


def _parent_parts(record: dict) -> list[str]:
    parts = record["category_path"].split(" / ")
    return parts[:-1] if len(parts) > 1 else []


def _reparent_aggregates(records: list[dict], components_by_row: dict[int, list[int]]) -> None:
    """Move an aggregate row up to the common parent of the rows it sums.

    CBO indents a total such as "Total Beneficiaries" beneath the last group
    of its components, which makes it look like a member of that group.  When
    every component sits above the total and their common parent is an
    ancestor of the total's apparent parent, the total belongs to that common
    parent instead.
    """

    if not components_by_row:
        return
    parent_by_row: dict[int, list[str]] = {}
    for record in records:
        parent_by_row.setdefault(record["source_row"], _parent_parts(record))
    new_parent: dict[int, list[str]] = {}
    for row, components in components_by_row.items():
        if row not in parent_by_row or not components or max(components) >= row:
            continue
        component_parents = [parent_by_row[item] for item in components if item in parent_by_row]
        if not component_parents:
            continue
        common: list[str] = []
        for parts in zip(*component_parents):
            if any(part != parts[0] for part in parts):
                break
            common.append(parts[0])
        current = parent_by_row[row]
        if len(common) < len(current) and current[: len(common)] == common:
            new_parent[row] = common
    if not new_parent:
        return
    for record in records:
        parent = new_parent.get(record["source_row"])
        if parent is None:
            continue
        record["category_path"] = " / ".join([*parent, record["category"]])
        record["is_total"] = "true"
        if record["program_id"] == "51317":
            record.update(_usda_hierarchy(record["category_path"], record["category"]))


def _nest_indented_components(
    records: list[dict], components_by_row: dict[int, list[int]], leaf_depths: dict[int, tuple]
) -> None:
    """Place indented components beneath the aggregate printed above them.

    Medicare prints "Part A" with its value and then, indented, the
    "Fee-for-service" and "Group plans" rows that sum to it.  The indented
    rows are details of Part A, not siblings of it.
    """

    parent_by_row: dict[int, list[str]] = {}
    path_by_row: dict[int, str] = {}
    for record in records:
        parent_by_row.setdefault(record["source_row"], _parent_parts(record))
        path_by_row.setdefault(record["source_row"], record["category_path"])
    data_rows = sorted(parent_by_row)
    new_parent: dict[int, str] = {}
    for row, components in components_by_row.items():
        if row not in leaf_depths or not components or min(components) <= row:
            continue
        following = [item for item in data_rows if row < item <= max(components)]
        if following != sorted(components):
            continue
        if not all(
            item in leaf_depths
            and leaf_depths[item] > leaf_depths[row]
            and parent_by_row.get(item) == parent_by_row[row]
            for item in components
        ):
            continue
        for item in components:
            new_parent[item] = path_by_row[row]
    for record in records:
        parent = new_parent.get(record["source_row"])
        if parent is not None:
            record["category_path"] = f"{parent} / {record['category']}"


def _looks_like_note(category: str) -> bool:
    lowered = category.lower()
    return lowered.startswith("note") or lowered.startswith("source")


def _begins_note_block(text_cells: list[tuple[int, str]]) -> bool:
    """Return whether a row starts a trailing notes/source section.

    A standalone ``Note:`` or ``Source:`` label often precedes rows containing
    numeric examples. Those numbers are explanatory prose, not observations
    under the preceding period header.
    """

    return any(
        column <= 3 and re.match(r"^(?:notes?|sources?)\s*[:.]", text, re.IGNORECASE)
        for column, text in text_cells
    )


def _get_row_category(worksheet, row: int) -> str:
    """Return the category text for *row*.

    Checks columns 1, 2, and 3 in order, returning the first non-empty value.
    This handles workbooks that use an indented multi-column layout where the
    category label appears in column 2 or 3 with earlier columns left blank.
    """
    for col in (1, 2, 3):
        cat = _to_text(worksheet.cell(row=row, column=col).value)
        if cat:
            return cat
    return ""


def _extract_unit_declaration(text: str) -> str | None:
    """Return the normalized unit string declared by *text*, or None.

    Detects three forms of unit declaration:

    1. A line whose primary content is a unit phrase, e.g.
       ``"Billions of dollars, by fiscal year"`` -> ``"Billions of dollars"``.
    2. A unit phrase inside a trailing parenthetical, e.g.
       ``"Federal Benefit Payments by Eligibility Category (Billions of dollars)"``
       -> ``"Billions of dollars"``.
    3. The standalone word ``"Dollars"`` (optionally with a footnote letter
       suffix), e.g. ``"Average Federal Spending per Enrollee (Dollars)c"``
       -> ``"Dollars"``.

    The returned string preserves the matched phrase's capitalization but
    strips footnote markers and surrounding punctuation so values are
    comparable downstream.
    """
    if not text:
        return None
    stripped = text.strip()
    if not stripped:
        return None
    # Form 3: standalone "Dollars" (line or paren); test first because it's
    # narrower than the generic phrase matcher.
    if DOLLARS_LINE_RE.match(stripped):
        return "Dollars"
    if re.search(r"\([^()]*\bin\s+dollars\s*\)\s*[a-z]?\s*$", stripped, re.IGNORECASE):
        return "Dollars"
    paren_dollars = DOLLARS_PAREN_RE.search(stripped)
    if paren_dollars:
        per_m = _PER_QUALIFIER_RE.search(stripped)
        if per_m:
            return f"Dollars per {per_m.group(1).lower()}"
        return "Dollars"
    # Form 2: unit phrase inside trailing parenthetical (e.g. section header).
    paren_match = UNIT_PAREN_RE.search(stripped) or UNIT_TRAILING_CLAUSE_RE.search(stripped)
    if paren_match:
        return paren_match.group(1).strip().rstrip(",").strip()
    measure = MEASURE_PAREN_RE.search(stripped)
    if measure:
        return _measure_unit(measure.group(1))
    measure_line = MEASURE_LINE_RE.match(stripped)
    if measure_line:
        return measure_line.group(1).capitalize()
    # Form 1: line whose primary content is a unit phrase.
    line_match = UNIT_LINE_RE.match(stripped)
    if line_match:
        return line_match.group(1).strip().rstrip(",").strip()
    return None


def _measure_unit(text: str) -> str:
    """Spell a physical or count measure consistently: "lb/acre" -> "Pounds per acre"."""

    words = " ".join(text.split()).lower()
    words = re.sub(r"\s*/\s*", " per ", words)
    words = re.sub(r"^lbs?\.?(?=\s)", "pounds", words)
    words = re.sub(r"^(billion|million|thousand)s?\s+(?:of\s+)?", r"\1s of ", words)
    return words[:1].upper() + words[1:]


def _normalize_unit_string(s: str) -> str:
    """Normalize a raw unit label (e.g. from the parse-plan YAML) to a consistent
    unit string.

    Handles embedded phrases such as ``'By Fiscal Year, Billions of Dollars'``
    or ``'Outlays in Millions of Dollars, by Fiscal Year'`` by finding the unit
    phrase anywhere in the string.  Returns the phrase with first-letter
    capitalisation and the remainder lower-cased for consistency across vintages.
    """
    if not s:
        return s
    phrase = _extract_unit_declaration(s)
    if phrase is None:
        m = re.search(rf"({_UNIT_PHRASE})", s, re.IGNORECASE)
        phrase = m.group(1).strip() if m else None
    if phrase:
        phrase = re.sub(r"\bof\s+of\b", "of", phrase, flags=re.IGNORECASE)
        phrase = re.sub(r"\b480-lb\b", "480 lb", phrase, flags=re.IGNORECASE)
        # Plain-cell reads concatenate a superscript footnote marker with the
        # final noun (for example, ``Number of Beneficiaries`` + superscript
        # ``e`` becomes ``Number of Beneficiariese``). Remove that marker only
        # from the closed set of nouns supported by the unit parser.
        phrase = re.sub(
            r"\b(beneficiaries|enrollees|recipients|households|borrowers|loans|"
            r"workers|cases|claims|jobs|hours|units|barrels|tons|adults|children|"
            r"students|veterans|survivors|participants|families|awards)([a-z])$",
            r"\1",
            phrase,
            flags=re.IGNORECASE,
        )
        phrase = phrase[:1].upper() + phrase[1:].lower()
        # "Percentage" and "Percent" name the same unit.
        return re.sub(r"^Percentage\b", "Percent", phrase)
    return s.strip()


def _program_id(filename: str) -> str:
    """Return the stable CBO source identifier at the start of a filename."""

    match = re.match(r"^(\d+)-", Path(filename).name)
    return match.group(1) if match else ""


def _canonical_program_name(filename: str) -> str:
    """Return a stable program label, falling back to the legacy inference."""

    return CANONICAL_PROGRAMS.get(_program_id(filename), _infer_program_name(filename))


def _exact_year(value: object) -> int | None:
    """Recognize a cell whose complete value is a four-digit year."""

    if isinstance(value, (datetime.datetime, datetime.date, bool)) or value is None:
        return None
    if isinstance(value, (int, float)):
        if float(value).is_integer():
            year = int(value)
            if PLAUSIBLE_YEAR_MIN <= year <= PLAUSIBLE_YEAR_MAX:
                return year
        return None
    match = YEAR_LABEL_RE.match(_to_text(value))
    if not match:
        return None
    year = int(match.group(1))
    return year if PLAUSIBLE_YEAR_MIN <= year <= PLAUSIBLE_YEAR_MAX else None


def _short_year_range(value: object, *, academic_header: bool = False) -> tuple[int, int] | None:
    """Recognize 2024-25, or 2024-2025 under an explicit academic-year header."""

    if not isinstance(value, str):
        return None
    match = SHORT_YEAR_RANGE_RE.match(_to_text(value))
    if not match:
        return None
    if len(match.group(2)) == 4 and not academic_header:
        return None
    start = int(match.group(1))
    end = int(match.group(2))
    if len(match.group(2)) == 2:
        end += (start // 100) * 100
        if end <= start:
            end += 100
    return (start, end) if end == start + 1 else None


def _range_period_type(worksheet, header_row: int) -> str:
    text = " ".join(
        value
        for row in range(max(1, header_row - 8), header_row + 1)
        for _, value in _row_text_cells(worksheet, row)
    ).lower()
    return "school_year" if "school year" in text else "award_year"


def _period_declaration(text_cells: list[tuple[int, str]]) -> tuple[str, int, int, str] | None:
    """Extract an explicitly named period from prose or a section label."""

    for _, text in text_cells:
        match = PERIOD_DECLARATION_RE.search(text)
        if not match:
            continue
        period_type = f"{match.group(1).lower()}_year"
        start = int(match.group(2))
        end_text = match.group(3)
        if end_text:
            if len(end_text) == 2:
                end = (start // 100) * 100 + int(end_text)
                if end <= start:
                    end += 100
            else:
                end = int(end_text)
        else:
            end = start
        return period_type, start, end, str(start) if start == end else f"{start}-{end}"
    return None


def _longest_consecutive_run(year_cells: list[tuple[int, int]]) -> int:
    """Return the longest adjacent-column run whose years increase by one."""

    longest = current = 0
    previous: tuple[int, int] | None = None
    for item in sorted(year_cells):
        if previous and item[0] == previous[0] + 1 and item[1] == previous[1] + 1:
            current += 1
        else:
            current = 1
        longest = max(longest, current)
        previous = item
    return longest


def _scan_columns(worksheet, plan: SheetPlan) -> list[int]:
    """Return every worksheet column that may carry a period header.

    Parse plans enumerate the annual fiscal-year columns only.  CBO tables
    place cumulative columns such as ``2027-2031`` between or immediately to
    the right of the annual columns, so every column from the first planned
    column to the last is scanned, plus a bounded trailing window; without it
    those published multiyear sums are silently dropped.
    """

    width = _sheet_width(worksheet)
    planned = set(plan.year_columns) | set(plan.period_window)
    if not planned:
        return list(range(1, min(width, 60) + 1))
    first, last = min(planned), max(planned)
    # Some plans list only the projection years; an actual-year column such as
    # "Actual, 2023" immediately to the left still carries published values.
    first = max(2, first - MAX_LEADING_PERIOD_COLUMNS)
    return list(range(first, min(width, last + MAX_TRAILING_PERIOD_COLUMNS) + 1))


def _candidate_header_rows(worksheet, plan: SheetPlan) -> list[int]:
    """Find coordinated year-header rows rather than scanning columns alone.

    A real header normally contains a consecutive run of years across adjacent
    columns.  Requiring that pattern prevents ordinary data values such as
    1,919 or 2,030 from being mistaken for column headers.
    """

    planned = set(plan.year_columns)
    columns = _scan_columns(worksheet, plan)
    initial_header_limit = max(
        plan.header_end_row,
        (plan.first_data_row - 1) if plan.first_data_row and plan.first_data_row > 1 else 0,
        min(MAX_YEAR_SCAN_ROWS, worksheet.max_row),
    )
    candidates: list[int] = []
    for row in range(1, worksheet.max_row + 1):
        year_cells = []
        other_number = False
        for column in columns:
            value = worksheet.cell(row, column).value
            year = _exact_year(value)
            short_range = _short_year_range(value, academic_header=plan.period_type in {"award_year", "school_year"})
            if year is not None:
                year_cells.append((column, year))
            elif short_range is not None:
                year_cells.append((column, short_range[0]))
            elif _parse_number(value) not in (None, 0):
                # A stray 0 is a placeholder some headers carry.
                other_number = True
        if not year_cells:
            continue
        # A data row whose values look like years ("Total Use": 1972, 2074,
        # 1977, 1978, ...) holds other numbers or years out of order.
        # Stacked cumulative headers ("2025-" above "2029") follow the
        # annual years and are left out of the order check.
        ordered = [
            year
            for column, year in sorted(year_cells)
            if _cumulative_start(worksheet, row, column, year) is None
        ]
        if other_number or any(later < earlier for earlier, later in zip(ordered, ordered[1:])):
            continue
        longest = _longest_consecutive_run(year_cells)
        # Two-year and one-year tables are accepted only in the initial header
        # area and only when the parse plan identifies the relevant columns.
        is_header = longest >= 3
        if not is_header and row <= initial_header_limit:
            # A lone value like the FY2023 credit reestimate of 2,026
            # looks exactly like a year, but is below the published header.
            is_header = longest >= 2 or (
                len(year_cells) == 1 and planned == {year_cells[0][0]} and row <= plan.header_end_row
            )
        if is_header:
            candidates.append(row)
    return candidates


def _cumulative_start(worksheet, header_row: int, column: int, end_year: int) -> int | None:
    """Read stacked headers such as ``2025-`` above ``2029``."""

    for row in range(header_row - 1, max(0, header_row - 4), -1):
        text = _to_text(worksheet.cell(row=row, column=column).value)
        match = re.search(r"((?:19|20)\d{2})\s*[-–—]\s*$", text)
        if match:
            start = int(match.group(1))
            if start < end_year:
                return start
    return None


def _stacked_actual_year(worksheet, header_row: int, column: int) -> int | None:
    """Read an actual-year label printed above the projection-year row.

    Some vintages put "Actual,\n2023" in the row above the annual years, so
    the actual column has no year on the header row itself.
    """

    if worksheet.cell(header_row, column).value not in (None, ""):
        return None
    for row in range(header_row - 1, max(0, header_row - 3), -1):
        value = worksheet.cell(row, column).value
        if isinstance(value, str) and re.match(r"\s*actual\b", value, re.IGNORECASE):
            return _exact_year(value)
    return None


def _period_blocks(worksheet, plan: SheetPlan) -> list[PeriodBlock]:
    """Return every coordinated period block on a worksheet."""

    blocks: list[PeriodBlock] = []
    planned = set(plan.year_columns)
    columns = _scan_columns(worksheet, plan)
    single_column = len(planned) == 1 if planned else len(columns) == 1
    for header_row in _candidate_header_rows(worksheet, plan):
        periods_by_column: dict[int, PeriodColumn] = {}
        academic_header = plan.period_type in {"award_year", "school_year"} or any(
            re.search(r"\b(?:award|school) year\b", text, re.IGNORECASE)
            for _, text in _row_text_cells(worksheet, header_row)
        )
        # A plan can identify only an actual-year column. Once a header is
        # found, follow the consecutive published years rather than truncating
        # the projections at the edge of the discovery window.
        def year_bounds(column: int) -> tuple[int, int] | None:
            value = worksheet.cell(header_row, column).value
            year = _exact_year(value)
            return (year, year) if year is not None else _short_year_range(value, academic_header=academic_header)

        last = columns[-1]
        previous = year_bounds(last)
        while last < _sheet_width(worksheet):
            following = year_bounds(last + 1)
            if not previous or following != (previous[0] + 1, previous[1] + 1):
                break
            last += 1
            previous = following
        for column in range(columns[0], last + 1):
            header_value = worksheet.cell(header_row, column).value
            short_range = _short_year_range(header_value, academic_header=academic_header)
            if short_range is not None:
                start_year, end_year = short_range
                periods_by_column[column] = PeriodColumn(
                    column=column,
                    period_type=_range_period_type(worksheet, header_row),
                    start_year=start_year,
                    end_year=end_year,
                    label=f"{start_year}-{end_year}",
                )
                continue

            end_year = _exact_year(header_value)
            if end_year is None:
                end_year = _stacked_actual_year(worksheet, header_row, column)
            if end_year is not None:
                start_year = _cumulative_start(worksheet, header_row, column, end_year)
                if start_year is not None:
                    periods_by_column[column] = PeriodColumn(
                        column=column,
                        period_type="cumulative_fiscal_years",
                        start_year=start_year,
                        end_year=end_year,
                        label=f"{start_year}-{end_year}",
                    )
                else:
                    periods_by_column[column] = PeriodColumn(
                        column=column,
                        period_type=plan.period_type,
                        start_year=end_year,
                        end_year=end_year,
                        label=str(end_year),
                    )
                continue

            # "2020-2030 (Percent)" under "Average Annual Rate of Growth" is a
            # growth rate over the projection period, not a cumulative sum.
            growth = re.fullmatch(
                r"\s*((?:19|20)\d{2})\s*[-–—]\s*((?:19|20)\d{2})\s*\(percent\)\s*",
                _to_text(header_value),
                re.IGNORECASE,
            )
            if growth and int(growth.group(1)) < int(growth.group(2)):
                start_year, end_year = int(growth.group(1)), int(growth.group(2))
                periods_by_column[column] = PeriodColumn(
                    column=column,
                    period_type=GROWTH_PERIOD_TYPE,
                    start_year=start_year,
                    end_year=end_year,
                    label=f"{start_year}-{end_year}",
                )
                continue

            # Some vintages put complete cumulative labels (for example,
            # ``2023-2027``) in a row immediately above the annual-year row.
            # USDA abbreviates the end year ("2021-31").
            for candidate_row in range(header_row, max(0, header_row - 4), -1):
                text = _to_text(worksheet.cell(candidate_row, column).value)
                match = re.fullmatch(
                    r"\s*(?:total,?\s*)?((?:19|20)\d{2})\s*[-–—]\s*((?:19|20)?\d{2})\s*", text, re.IGNORECASE
                )
                if not match:
                    continue
                start_year = int(match.group(1))
                end_year = int(match.group(2))
                if len(match.group(2)) == 2:
                    end_year += (start_year // 100) * 100
                if start_year < end_year:
                    periods_by_column[column] = PeriodColumn(
                        column=column,
                        period_type="cumulative_fiscal_years",
                        start_year=start_year,
                        end_year=end_year,
                        label=f"{start_year}-{end_year}",
                    )
                    break

        if not periods_by_column:
            continue

        annual = list(periods_by_column.values())
        last_column = annual[-1].column
        if (
            len(annual) >= 2
            and _to_text(worksheet.cell(header_row, last_column + 1).value).casefold() == "total"
            and all(p.period_type == "fiscal_year" and p.start_year == p.end_year for p in annual)
            and all(b.column == a.column + 1 and b.end_year == a.end_year + 1 for a, b in zip(annual, annual[1:]))
        ):
            start, end = annual[0].start_year, annual[-1].end_year
            periods_by_column[last_column + 1] = PeriodColumn(
                last_column + 1, "cumulative_fiscal_years", start, end, f"{start}-{end}"
            )

        # Split blocks only on true blank-column gaps. Cumulative columns are
        # adjacent to annual columns and intentionally remain in the same block.
        # A spacer column between consecutive years (2021, blank, 2022), or
        # before a cumulative column such as "2021-2026", does not start a new
        # block.
        groups: list[list[PeriodColumn]] = []
        for period in [periods_by_column[column] for column in sorted(periods_by_column)]:
            previous = groups[-1][-1] if groups else None
            bridges_spacer = (
                previous is not None
                and period.column - previous.column <= 2
                and (
                    period.period_type == "cumulative_fiscal_years"
                    or (
                        previous.end_year is not None
                        and previous.start_year == previous.end_year
                        and period.start_year == period.end_year == previous.end_year + 1
                    )
                )
            )
            if not groups or (period.column > previous.column + 1 and not bridges_spacer):
                groups.append([period])
            else:
                groups[-1].append(period)
        for group in groups:
            if len(group) < 2 and not single_column:
                continue
            blocks.append(PeriodBlock(header_row=header_row, periods=tuple(group)))
    return blocks


def _period_basis_by_row(worksheet, blocks: list[PeriodBlock]) -> dict[int, str]:
    """Return the period basis in effect at each worksheet row.

    A CBO worksheet routinely carries a fiscal-year budget panel, a
    calendar-year participation panel keyed to December 31, and a calendar-year
    assumptions panel under a single set of year headers.  The basis is
    therefore read from the section labels as the sheet is scanned rather than
    taken once from the parse plan.  Rows that carry values under the active
    period header are treated as data, so a category label that happens to name
    a period cannot redefine the basis for the rows beneath it.
    """

    columns_by_header: dict[int, set[int]] = defaultdict(set)
    for block in blocks:
        columns_by_header[block.header_row].update(period.column for period in block.periods)

    basis_by_row: dict[int, str] = {}
    current_columns: tuple[int, ...] = ()
    current_basis = ""
    for row in range(1, worksheet.max_row + 1):
        if row in columns_by_header:
            current_columns = tuple(sorted(columns_by_header[row]))
            basis_by_row[row] = current_basis
            continue
        declared = _row_period_basis(_row_text_cells(worksheet, row))
        if declared and not _row_has_number(worksheet, row, current_columns):
            current_basis = declared
        basis_by_row[row] = current_basis
    return basis_by_row


def _resolved_period_type(period: PeriodColumn, basis: str, category_path: str) -> str:
    """Apply the worksheet's declared basis to one period column."""

    if period.period_type in {"cumulative_fiscal_years", GROWTH_PERIOD_TYPE}:
        return period.period_type
    return _period_type_for_row(basis or period.period_type, category_path)


def _period_type_for_row(default_type: str, text: str) -> str:
    """Apply row-level period semantics explicitly stated by the source."""

    if default_type == "cumulative_fiscal_years":
        return default_type
    lowered = text.lower()
    if "calendar year" in lowered:
        return "calendar_year"
    if "award year" in lowered:
        return "award_year"
    if "school year" in lowered:
        return "school_year"
    return default_type


def _is_meaningful_text(text: str) -> bool:
    if not text:
        return False
    stripped = text.strip()
    if not stripped or re.fullmatch(r"[_—–-]+", stripped):
        return False
    lowered = stripped.lower()
    if lowered in {"continued", "congressional budget office"}:
        return False
    # Template instructions left in some workbooks, such as
    # "(if info not provided, hide rows)", are not source labels.
    if re.fullmatch(r"\(.*\bhide\s+rows?\b.*\)", lowered):
        return False
    if re.fullmatch(r"cbo.?s\s+.+\s+baseline", lowered):
        return False
    if re.fullmatch(r"(?:january|february|march|april|may|june|july|august|september|october|november|december)\s+\d{4}", lowered):
        return False
    return True


def _row_text_cells(worksheet, row: int, max_column: int | None = None) -> list[tuple[int, str]]:
    width = _sheet_width(worksheet)
    limit = min(width, max_column or width, 80)
    cells: list[tuple[int, str]] = []
    for column in range(1, limit + 1):
        value = worksheet.cell(row=row, column=column).value
        if isinstance(value, str):
            # " / " separates category_path levels, so a label such as
            # "Other Costs / Receipts" is kept as one level.
            text = _to_text(value).replace(" / ", "/")
            if _is_meaningful_text(text):
                cells.append((column, text))
    return cells


def _row_unit(text_cells: list[tuple[int, str]]) -> str | None:
    detected: list[str] = []
    for _, text in text_cells:
        unit = _extract_unit_declaration(text)
        if unit:
            detected.append(_normalize_unit_string(unit))
    return detected[-1] if detected else None


def _unit_for_category(category_path: str, current_unit: str) -> str:
    """Use an explicit metric label when it is more specific than sheet metadata."""

    explicit = _extract_unit_declaration(category_path)
    if explicit:
        return _normalize_unit_string(explicit)
    lowered = category_path.lower()
    if "%" in category_path or re.search(r"\b(?:interest|unemployment) rate\b", lowered):
        return "Percent"
    if re.search(r"\bas a percentage of\b", lowered):
        return "Percent"
    if re.search(r"\bloss ratio\b", lowered):
        return "Ratio"
    leaf = lowered.rsplit(" / ", 1)[-1]
    if re.search(r"\b(?:maximum|average) monthly benefit\b", leaf) and re.match(
        r"(?:billions|millions|thousands) of dollars$", (current_unit or "").lower()
    ):
        # A per-person benefit amount printed beneath an aggregate-dollar table.
        return "Dollars"
    return current_unit or "Unknown"


def _build_unit_map(worksheet, plan: SheetPlan, year_columns: list[int]) -> dict[int, str]:
    """Return a map of *row* -> unit string in effect for that row.

    Pre-scans the sheet row-by-row, updating the running unit whenever a row's
    column-A text contains a unit declaration (see :func:`_extract_unit_declaration`).
    Rows that contain numeric data in any year column are NOT treated as unit
    declarations even if their text matches a unit pattern, because legitimate
    data rows occasionally include unit-like words.

    The default starting unit is ``plan.unit`` (from the parse plan), so sheets
    with no mid-sheet unit changes preserve their existing behavior.
    """
    row_unit: dict[int, str] = {}
    current = plan.unit
    for row in range(1, worksheet.max_row + 1):
        text_a = _to_text(worksheet.cell(row=row, column=1).value)
        if text_a:
            has_numeric_data = any(
                _parse_number(worksheet.cell(row=row, column=col).value) is not None
                for col in year_columns
            )
            if not has_numeric_data:
                detected = _extract_unit_declaration(text_a)
                if detected:
                    current = detected
        row_unit[row] = current
    return row_unit


def _extract_years(worksheet, plan: SheetPlan) -> dict[int, int]:
    """Return the annual fiscal-year columns in the first detected block.

    The transformation itself consumes :func:`_period_blocks` so cumulative
    and non-fiscal periods are preserved without overloading ``fiscal_year``.
    """

    for block in _period_blocks(worksheet, plan):
        years = {
            period.column: period.end_year
            for period in block.periods
            if period.period_type == "fiscal_year" and period.end_year is not None
        }
        if years:
            return years
    return {}


def _infer_first_data_row(worksheet, plan: SheetPlan, year_columns: list[int] | None = None) -> int | None:
    active_year_columns = year_columns if year_columns is not None else plan.year_columns
    if not active_year_columns:
        return None
    for row in range(plan.header_end_row + 1, worksheet.max_row + 1):
        category = _get_row_category(worksheet, row)
        if not category:
            continue
        if _looks_like_note(category):
            continue
        parsed_values = [_parse_number(worksheet.cell(row=row, column=col).value) for col in active_year_columns]
        has_value = any(value is not None for value in parsed_values)
        if has_value:
            return row
    return None


def _infer_program_name(filename: str) -> str:
    """Infer a display program name from CBO workbook filenames.

    Typical filenames follow `<id>-<year>-<month>-<program>.xlsx`, e.g.
    `51293-2024-06-childnutrition.xlsx`. If this shape is not present, the
    entire stem is used.
    """
    stem = Path(filename).stem.replace("_", "-")
    parts = stem.split("-")
    if len(parts) >= 4:
        name = "-".join(parts[3:])
    else:
        name = stem
    return " ".join(token for token in re.split(r"[-\s]+", name) if token).title()


def _find_sheet(sheetnames: list[str], target: str) -> str | None:
    """Return the actual sheet name from *sheetnames* that matches *target*.

    Tries an exact match first, then falls back to a whitespace-stripped
    comparison so that sheet names with incidental trailing spaces (a common
    Excel authoring artefact) are handled transparently.
    """
    if target in sheetnames:
        return target
    target_stripped = target.strip()
    for name in sheetnames:
        if name.strip() == target_stripped:
            return name
    return None


def _read_plan(path: Path) -> list[SheetPlan]:
    """Load the shared, validated parse-plan model with normalized units."""

    return [
        replace(
            plan,
            unit=_normalize_unit_string(plan.unit),
            unit_overrides=tuple(
                replace(item, value=_normalize_unit_string(item.value)) for item in plan.unit_overrides
            ),
        )
        for plan in load_sheet_plans(path)
    ]


def _in_slice(plan: SheetPlan, slice_name: str) -> bool:
    if slice_name == "all":
        return True
    dataset = plan.output_dataset.lower()
    if slice_name == "remaining-programs":
        return not any(kw in dataset for kw in HEALTH_KEYWORDS) and not any(
            kw in dataset for kw in INCOME_SECURITY_KEYWORDS
        )
    keywords = SLICE_KEYWORDS.get(slice_name, ())
    return any(keyword in dataset for keyword in keywords)


def _write_dataset(path: Path, rows: list[dict]) -> None:
    path.parent.mkdir(parents=True, exist_ok=True)
    fieldnames = USDA_OUTPUT_COLUMNS if rows and "table_title" in rows[0] else OUTPUT_COLUMNS
    with path.open("w", encoding="utf-8", newline="") as handle:
        writer = csv.DictWriter(handle, fieldnames=fieldnames, lineterminator="\n")
        writer.writeheader()
        writer.writerows(rows)


def _append_error(errors: list[str], workbook: str, sheet: str, reason: str) -> None:
    errors.append(f"{workbook}\t{sheet}\t{reason}")


def _category_path(section_by_column: dict[int, str], category: str, category_column: int) -> str:
    """Combine structural headings with a leaf label without duplicating text."""

    parts: list[str] = []
    for column, heading in sorted(section_by_column.items()):
        if column > category_column:
            continue
        normalized = heading.strip()
        if normalized and (not parts or normalized.casefold() != parts[-1].casefold()):
            parts.append(normalized)
    if not parts or category.casefold() != parts[-1].casefold():
        parts.append(category)
    return " / ".join(parts)


def _combined_category_path(
    structural: dict[int, str], inline: dict[int, str], category: str, category_column: int
) -> str:
    """Build a path when structural and inline labels share indentation columns."""

    parts: list[str] = []
    for headings, include_same_column in ((structural, True), (inline, False)):
        for column, heading in sorted(headings.items()):
            if column > category_column or (column == category_column and not include_same_column):
                continue
            normalized = heading.strip()
            if normalized and normalized.casefold() not in {part.casefold() for part in parts}:
                parts.append(normalized)
    if category.casefold() not in {part.casefold() for part in parts}:
        parts.append(category)
    return " / ".join(parts)


def _record(
    plan: SheetPlan,
    category: str,
    category_path: str,
    period_type: str,
    start_year: int | None,
    end_year: int | None,
    period_label: str,
    value: float | None,
    unit: str,
    row: int,
    column: int,
    value_marker: str = "",
    value_note: str = "",
    value_status: str = "",
) -> dict:
    """Build one normalized observation with complete source-cell lineage."""

    if not value_status:
        value_status = "reported" if value is not None else "source_marker" if value_marker else "not_reported"
    if value_status not in VALUE_STATUSES:
        raise ValueError(f"Unsupported value_status: {value_status}")
    program_id = _program_id(plan.workbook)
    fiscal_year: int | str = end_year if period_type == "fiscal_year" and end_year is not None else ""
    # ``year`` carries the single year an observation belongs to whatever its
    # basis, so a consumer does not have to branch on period_type to plot a
    # calendar-year series alongside a fiscal-year one.  Multiyear periods
    # leave it blank.
    year: int | str = end_year if end_year is not None and start_year == end_year else ""
    record = {
        "program": _canonical_program_name(plan.workbook),
        "category": category,
        "fiscal_year": fiscal_year,
        "year": year,
        "value": value if value is not None else "",
        "value_marker": value_marker,
        "value_note": value_note,
        "value_status": value_status,
        "unit": unit or "Unknown",
        "source_file": plan.workbook,
        "source_sheet": plan.sheet,
        "is_total": str(_is_total(category_path)).lower(),
        "program_id": program_id,
        "category_path": category_path,
    }
    if program_id == "51317":
        record.update(_usda_hierarchy(category_path, category))
    record.update({
        "period_type": period_type,
        "period_start_year": start_year if start_year is not None else "",
        "period_end_year": end_year if end_year is not None else "",
        "period_label": period_label,
        "source_row": row,
        "source_column": column,
    })
    return record


UNIT_WORDS_RE = re.compile(
    r"\b(?:(?:billions?|millions?|thousands?|trillions?|hundreds?)(?:\s+of\s+\w+)?"
    r"|dollars(?:\s+per\s+\w+)?|percent(?:age)?)\b",
    re.IGNORECASE,
)


def _is_unit_or_basis_line(text: str) -> bool:
    """Return whether *text* only states a unit and/or period basis."""

    remainder = UNIT_WORDS_RE.sub(" ", text)
    remainder = re.sub(r"\bby\s+(?:fiscal|calendar|award|school)\s+years?\b", " ", remainder, flags=re.IGNORECASE)
    if remainder == text:
        return False
    words = re.findall(r"[A-Za-z]+", remainder.lower())
    return all(word in {"in", "of", "and", "the", "dollars", "by"} for word in words)


def _is_bare_unit_label(text: str) -> bool:
    """Return whether *text* is only a unit phrase, such as "(Millions of people)".

    "Number of Insured People" is excluded: it names a measure.
    """

    return bool(
        _extract_unit_declaration(text)
        and re.fullmatch(r"\s*\(?\s*" + _UNIT_PHRASE + r"[^)]*\)?\s*", text, re.IGNORECASE)
        and not re.match(r"\s*number\s+of\b", text, re.IGNORECASE)
    )


def _bare_unit_label(text_cells: list[tuple[int, str]], period_start_column: int) -> tuple[int, str] | None:
    for column, text in reversed(text_cells):
        if column < period_start_column and not text.lstrip().startswith("(") and _is_bare_unit_label(text):
            return column, text
    return None


def _sibling_unit_label(
    worksheet, row: int, text_cells: list[tuple[int, str]], period_start_column: int
) -> tuple[int, str] | None:
    """Return a unit phrase that is a row's own label.

    "Millions of children" and "Millions of adults" on adjacent rows beneath
    "Enrollment" tell the rows apart, so each is the row's label.  A lone unit
    line, or a parenthesized one such as "(Millions of people)", only
    qualifies the label above it.
    """

    label = _bare_unit_label(text_cells, period_start_column)
    if label is None:
        return None
    for neighbor in (row - 1, row + 1):
        if neighbor < 1:
            continue
        other = _bare_unit_label(_row_text_cells(worksheet, neighbor), period_start_column)
        if other is not None and other[1].casefold() != label[1].casefold():
            return label
    return None


def _heading_candidates(text_cells: list[tuple[int, str]], period_start_column: int) -> list[tuple[int, str]]:
    candidates: list[tuple[int, str]] = []
    for column, text in text_cells:
        if column >= period_start_column or _looks_like_note(text):
            continue
        if _parse_number(text) is not None or _exact_year(text) is not None:
            continue
        # "n.a." and "*" stand in for values; they never label a row.
        if NOT_AVAILABLE_RE.match(text) or ASTERISK_MARKER_RE.match(text):
            continue
        # A bare "By calendar year" line states the basis for the rows beneath
        # it; it is not a level of the category hierarchy.
        if PERIOD_BASIS_LINE_RE.match(text) or _is_unit_or_basis_line(text):
            continue
        if _is_bare_unit_label(text):
            continue
        candidates.append((column, text))
    return candidates


def _update_sections(section_by_column: dict[int, str], headings: list[tuple[int, str]]) -> None:
    for column, heading in headings:
        for existing_column in [key for key in section_by_column if key >= column]:
            del section_by_column[existing_column]
        section_by_column[column] = heading


def _unit_above_header(worksheet, header_row: int) -> str:
    """Return a unit line printed just above a repeated period header.

    Footnotes often sit between two tables, so a unit line under them is not
    reached by the row-by-row scan; it is looked up from the header instead.
    """

    for row in range(header_row - 1, max(0, header_row - 9), -1):
        if any(_parse_number(cell.value) is not None for cell in worksheet[row]):
            return ""
        unit = _row_unit(_row_text_cells(worksheet, row))
        if unit:
            return unit
    return ""


PLACEHOLDER_CELL_RE = re.compile(r"^\s*(?:[-\u2013\u2014*]+|n\.?a\.?)\s*$", re.IGNORECASE)


def _nearest_table_heading(
    worksheet,
    header_row: int,
    period_start_column: int,
    period_columns: tuple[int, ...] = (),
) -> str:
    """Return the closest descriptive title immediately above a period header.

    Sheets that repeat the year headers partway down, such as the Social
    Security assumptions panel, sit directly beneath the last data row of the
    previous table.  The search stops at a labeled row carrying values under
    the period columns so that a detail line of the previous table is never
    mistaken for the title of the table below it.
    """

    def is_title(text: str) -> bool:
        lowered = text.lower()
        if lowered in {"actual", "estimated", "projected", "actual and projected"}:
            return False
        return not ("baseline" in lowered and ("cbo" in lowered or "budget office" in lowered))

    for row in range(header_row - 1, max(0, header_row - 9), -1):
        candidates = [
            text
            for _, text in _heading_candidates(_row_text_cells(worksheet, row), period_start_column)
            if is_title(text)
        ]
        # Dashes and other markers fill the period cells of data rows too.
        # A previous table's periods need not line up with this one's, so
        # every column is considered.
        values_in_row = sum(
            1
            for cell in worksheet[row]
            if _parse_number(cell.value) is not None or PLACEHOLDER_CELL_RE.match(_to_text(cell.value))
        )
        if values_in_row:
            if candidates:
                # A labeled data row of the previous table: anything higher
                # up belongs to that table, not to this one.
                break
            continue
        if candidates:
            return candidates[-1]
    return ""


WRAPPED_LABEL_END_RE = re.compile(
    # Lowercase articles only, so "Part A" is not read as a wrapped label.
    r"(?:,|\b(?:with|for|of|and|or|to|in|the|on|by|from|including)|\b(?-i:a|an))\s*$", re.IGNORECASE
)
CLOSING_LABEL_RES = (
    re.compile(r"^(?:sub)?total,?\s+(?:for\s+)?(.+)$", re.IGNORECASE),
    re.compile(r"^all\s+(.+)$", re.IGNORECASE),
    re.compile(r"^(.+?),?\s+(?:sub)?total$", re.IGNORECASE),
)


@dataclass
class _Heading:
    """One open level of the row-label hierarchy.

    ``mode`` records how the level was first used: ``new`` (no child yet),
    ``nested`` (its first child was deeper), ``flat`` (it adopted data rows at
    its own depth), or ``chain`` (it was immediately followed by another
    heading at its own depth, as in a title wrapped over a sub-title).
    """

    key: tuple
    text: str
    row: int
    mode: str = "new"


def _heading_rank(text: str, is_leaf: bool) -> int:
    """Return the relative weight of a label at a given indentation.

    Two words of capitals mark a panel title ("KEY ASSUMPTIONS"), and a
    heading that declares a unit introduces a measure ("Cost Per Beneficiary
    (Dollars)").  Both outrank ordinary labels at the same indentation.
    """

    if is_leaf:
        return 2
    letters = re.sub(r"[^A-Za-z]", "", text)
    if letters and letters.isupper() and len(re.findall(r"[A-Za-z]{3,}", text)) >= 2:
        return 0
    if _extract_unit_declaration(text):
        return 1
    trailing = re.search(r"\(([^()]*)\)\s*$", text)
    if trailing and re.search(_UNIT_PHRASE, trailing.group(1), re.IGNORECASE):
        return 1
    return 2


def _label_key(
    worksheet,
    row: int,
    column: int,
    text: str,
    is_leaf: bool,
    panel_titles: frozenset[tuple[int, int]] = frozenset(),
) -> tuple:
    """Return a sortable depth for a label: column, then indentation, then rank."""

    if column == 0:
        return (0, 0.0, 0, 1)
    cell = worksheet.cell(row=row, column=column)
    indent = 0.0
    alignment = getattr(cell, "alignment", None)
    if alignment is not None and alignment.indent:
        indent = float(alignment.indent)
    raw = cell.value if isinstance(cell.value, str) else ""
    spaces = len(raw) - len(raw.lstrip(" \u00a0"))
    if not is_leaf and (row, column) in panel_titles:
        # A heading merged across the table ("Key Assumptions") is a panel
        # title even when it is not written in capitals.
        return (column, indent, spaces, 0)
    return (column, indent, spaces, _heading_rank(text, is_leaf))


def _panel_title_cells(worksheet, blocks: list[PeriodBlock]) -> frozenset[tuple[int, int]]:
    """Return anchors of merged label cells stretched across the period columns."""

    columns = {period.column for block in blocks for period in block.periods}
    anchors = set()
    for merged in worksheet.merged_cells.ranges:
        if merged.min_row != merged.max_row:
            continue
        covered = sum(1 for column in columns if merged.min_col <= column <= merged.max_col)
        if covered >= 2 and covered * 2 >= len(columns) and merged.min_col not in columns:
            anchors.add((merged.min_row, merged.min_col))
    return frozenset(anchors)


def _spanning_heading(
    text_cells: list[tuple[int, str]], periods: list[PeriodColumn]
) -> list[tuple[int, str]]:
    """Return a section title written across the period columns.

    Some trust-fund tables center "Outgo From Trust Funds" in a merged range
    over the year columns rather than in the label column.  Such a title is
    the only text on its row.  It is keyed at column 0 so it sits above the
    row labels it introduces.
    """

    if len(text_cells) != 1:
        return []
    column, text = text_cells[0]
    columns = {period.column for period in periods}
    if column not in columns or len(text) > 120:
        return []
    if _parse_number(text) is not None or _exact_year(text) is not None or _short_year_range(text):
        return []
    if FOOTNOTE_DEFINITION_RE.match(text) or NOT_AVAILABLE_RE.match(text) or _looks_like_note(text):
        return []
    if not re.search(r"[A-Za-z]{3,}", text) or _heading_candidates([(0, text)], 1) == []:
        return []
    return [(0, text)]


def _leaves_measure(stack: list[_Heading], heading: _Heading, seen: list[_Heading]) -> int | None:
    """Return the index of a measure heading that *heading* closes.

    SSDI tables list "Disabled workers" as a group inside each measure, then
    open a separate "Disabled Workers" flow block at the measure's own
    indentation.  A heading that repeats a group label already used inside a
    measure, at the same or a shallower depth, starts a sibling block rather
    than a second child with the same name.
    """

    for index, entry in enumerate(stack):
        if entry.key[3] != 1 or entry.key[:3] != heading.key[:3]:
            continue
        for earlier in seen:
            if (
                earlier.row > entry.row
                and earlier.key >= heading.key
                and _heading_name(earlier.text) == _heading_name(heading.text)
            ):
                return index
    return None


def _heading_name(text: str) -> str:
    return text.rstrip(" *\u00a0").casefold()


def _push_heading(stack: list[_Heading], heading: _Heading) -> None:
    while stack:
        top = stack[-1]
        if top.key > heading.key:
            stack.pop()
            continue
        if top.key == heading.key:
            if top.mode == "new":
                top.mode = "chain"
                break
            if top.mode == "chain":
                break
            stack.pop()
            continue
        if top.mode == "new":
            top.mode = "nested"
        break
    stack.append(heading)


def _place_leaf(stack: list[_Heading], key: tuple) -> None:
    """Close the levels a data row at depth *key* cannot belong to."""

    while stack:
        top = stack[-1]
        if top.key > key:
            stack.pop()
            continue
        if top.key == key:
            if top.mode == "new":
                top.mode = "flat"
            if top.mode == "nested":
                stack.pop()
                continue
            break
        if top.mode == "new":
            top.mode = "nested"
        break


def _closed_level(stack: list[_Heading], category: str) -> int | None:
    """Return the stack index a "Total, X" or "All X" row summarizes."""

    for pattern in CLOSING_LABEL_RES:
        match = pattern.match(category.strip())
        if not match:
            continue
        target = match.group(1).strip().casefold()
        for index in range(len(stack) - 1, -1, -1):
            if stack[index].text.strip().casefold() == target:
                return index
    return None


def _stack_path(table_heading: str, stack: list[_Heading], category: str) -> str:
    parts: list[str] = []
    for text in [table_heading, *(item.text for item in stack)]:
        normalized = text.strip()
        if normalized and (not parts or normalized.casefold() != parts[-1].casefold()):
            parts.append(normalized)
    if not parts or category.casefold() != parts[-1].casefold():
        parts.append(category)
    return " / ".join(parts)


def _records_from_period_table(worksheet, plan: SheetPlan, blocks: list[PeriodBlock]) -> list[dict]:
    """Parse column-oriented tables while preserving headings and period types.

    Row labels are placed in a hierarchy by their column, alignment indent,
    and leading spaces.  A heading opens a level; a data row closes every
    level at or below its own depth unless that level adopted rows at the
    same depth.  Wrapped labels are joined, and "Total, X" rows are attached
    to the level X they summarize.
    """

    blocks_by_row: dict[int, list[PeriodColumn]] = defaultdict(list)
    panel_titles = _panel_title_cells(worksheet, blocks)
    subheading_rows = set(plan.subheading_rows)
    parent_by_heading = {child: parent for parent, child in plan.heading_parents}
    for block in blocks:
        blocks_by_row[block.header_row].extend(block.periods)

    marker_definitions = _marker_definitions(worksheet)
    basis_by_row = _period_basis_by_row(worksheet, blocks)
    window = set(plan.period_window)
    join_rows = {first: second for first, second in plan.label_joins}
    consumed_continuations: set[int] = set()
    joined_inline_columns: dict[int, int] = {}
    top_level_rows = set(plan.top_level_rows)
    current_periods: list[PeriodColumn] = []
    current_unit = plan.unit
    # Whether a unit line has appeared since the last data row.  A repeated
    # period header with no unit line of its own continues the sheet-level
    # unit rather than the unit of the previous table's last section.
    unit_declared = False
    last_data_row = 0
    stack: list[_Heading] = []
    pending_label: tuple[int, str, int] | None = None
    held_join: tuple[_Heading, int | None] | None = None
    records: list[dict] = []
    leaf_depths: dict[int, tuple] = {}
    closing_rows: set[int] = set()
    # Data starts beneath the first period header.  A parse-plan
    # first_data_row further down would hide genuine rows, so it is not used
    # to skip rows here.
    minimum_data_row = min(block.header_row for block in blocks) + 1
    table_heading = ""
    in_note_block = False

    seen_headings: list[_Heading] = []

    def push(heading: _Heading) -> None:
        closed_measure = _leaves_measure(stack, heading, seen_headings)
        if closed_measure is not None:
            del stack[closed_measure:]
        parent_row = parent_by_heading.pop(heading.row, None)
        if parent_row is not None:
            index = next((i for i, level in enumerate(stack) if level.row == parent_row), None)
            if index is None:
                raise ValueError(f"{plan.workbook} / {plan.sheet}: parent heading {parent_row} not open at row {heading.row}")
            del stack[index + 1:]
            heading = _Heading((*stack[-1].key, 1), heading.text, heading.row)
        elif heading.row in subheading_rows and stack:
            # The parse plan marks a heading the source prints at the same
            # indent as the heading it belongs to, such as USDA's
            # "Sequestration" beneath each conservation program.
            heading = _Heading((*stack[-1].key, 1), heading.text, heading.row)
        _push_heading(stack, heading)
        seen_headings.append(heading)

    def new_heading(row: int, column: int, text: str) -> _Heading:
        return _Heading(_label_key(worksheet, row, column, text, False, panel_titles), text, row)

    def release_join() -> None:
        nonlocal held_join
        if held_join is not None:
            push(held_join[0])
            held_join = None

    for row in range(1, worksheet.max_row + 1):
        if row in consumed_continuations:
            continue
        text_cells = _row_text_cells(worksheet, row)

        if row in blocks_by_row:
            unique = {period.column: period for period in blocks_by_row[row]}
            current_periods = [unique[column] for column in sorted(unique)]
            table_heading = (
                _nearest_table_heading(worksheet, row, min(unique), tuple(sorted(unique)))
                or table_heading
            )
            if row > minimum_data_row and not unit_declared:
                current_unit = _unit_above_header(worksheet, row) or plan.unit or current_unit
            stack.clear()
            seen_headings.clear()
            pending_label = None
            held_join = None
            in_note_block = False
            continue
        if not current_periods or row < minimum_data_row:
            detected_unit = _row_unit(text_cells)
            if detected_unit:
                current_unit = detected_unit
            continue
        if _begins_note_block(text_cells):
            in_note_block = True
            pending_label = None
            held_join = None
            continue
        if in_note_block:
            continue
        if row in top_level_rows:
            # The parse plan marks a row the source places back at the top
            # level even though no indentation closes the heading above it.
            stack.clear()
            pending_label = None
            held_join = None

        period_start_column = min(period.column for period in current_periods)
        observations: list[tuple[PeriodColumn, float | None, str, str, str]] = []
        for period in current_periods:
            observation = _cell_observation(worksheet, row, period, marker_definitions)
            if observation is not None:
                observations.append((period, *observation))
        if all(item[1] is None and NOT_REPORTED_MARKER_RE.match(item[2]) for item in observations):
            # "n.a." beside a heading such as "Purchased care" is template
            # filler; only a row that reports something is a data row.
            observations = []
        headings = _heading_candidates(text_cells, period_start_column)
        if row in joined_inline_columns:
            headings = [(col, text) for col, text in headings if col != joined_inline_columns[row]]

        if not observations:
            if not text_cells:
                continue
            if not headings:
                headings = _spanning_heading(text_cells, current_periods)
            # Only label rows change the running unit.  A data row such as
            # "Share of Originations (Percent)" states its own unit and must
            # not relabel the rows that follow it.
            detected_unit = _row_unit(text_cells)
            if detected_unit:
                current_unit = detected_unit
                unit_declared = True
            if all(PERIOD_BASIS_LINE_RE.match(text) for _, text in text_cells):
                # "By Fiscal Year" between panels ends the panel above it;
                # headings opened since the last data row still apply.
                release_join()
                stack[:] = [level for level in stack if level.row > last_data_row]
                pending_label = None
                continue
            if not headings:
                continue
            if held_join is not None and len(headings) == 1:
                held, expected_row = held_join
                column, text = headings[0]
                if (expected_row or held.row + 1) == row and column >= held.key[0]:
                    # "Benefits, Adjusted for Recoveries, AAP," over "and
                    # Timing Shifts": one heading wrapped onto two lines.
                    merged = _Heading(held.key, f"{held.text} {text}", held.row)
                    held_join = None
                    if row in join_rows:
                        held_join = (merged, join_rows[row])
                    elif WRAPPED_LABEL_END_RE.search(text):
                        held_join = (merged, None)
                    else:
                        push(merged)
                    pending_label = (held.key[0], merged.text, held.row)
                    continue
            release_join()
            for column, text in headings[:-1]:
                push(new_heading(row, column, text))
            column, text = headings[-1]
            heading = new_heading(row, column, text)
            if row in join_rows or WRAPPED_LABEL_END_RE.search(text):
                held_join = (heading, join_rows.get(row))
            else:
                push(heading)
            pending_label = (column, text, row)
            continue

        label_candidates = headings
        unit_label = _sibling_unit_label(worksheet, row, text_cells, period_start_column)
        stack_for_leaf: list[_Heading] | None = None
        joined_prefix = ""
        leaf_key: tuple | None = None
        if held_join is not None:
            heading, expected_row = held_join
            continues = (
                (expected_row is None or expected_row == row)
                and (not label_candidates or label_candidates[-1][0] >= heading.key[0])
            )
            if continues:
                joined_prefix = heading.text
                leaf_key = (*heading.key[:3], 2)
                held_join = None
            else:
                release_join()
        if label_candidates:
            category_column, category = label_candidates[-1]
            if joined_prefix:
                category = f"{joined_prefix} {category}"
            if row in join_rows:
                # The number can be on the first printed line of the label.
                continuation = join_rows[row]
                tail = _heading_candidates(_row_text_cells(worksheet, continuation), period_start_column)
                tail_has_values = any(
                    _cell_observation(worksheet, continuation, p, marker_definitions) is not None
                    for p in current_periods
                )
                if (
                    len(label_candidates) == len(tail) == 2 and tail_has_values
                    and [col for col, _ in label_candidates] == [col for col, _ in tail]
                ):
                    # Two measure rows share one wrapped account heading. Keep
                    # both measure leaves and push the complete account only once.
                    col, first = label_candidates[0]
                    label_candidates = [(col, f"{first} {tail[0][1]}"), label_candidates[-1]]
                    joined_inline_columns[continuation] = col
                elif len(tail) == 1 and not tail_has_values:
                    category = f"{category} {tail[0][1]}"
                    consumed_continuations.add(continuation)
                else:
                    raise ValueError(f"{plan.workbook} / {plan.sheet}: invalid label continuation at row {continuation}")
        elif joined_prefix:
            category_column, category = leaf_key[0], joined_prefix
        elif plan.row_label(row):
            category_column, category = 1, plan.row_label(row)
        elif unit_label is not None:
            category_column, category = unit_label
        elif pending_label and row - pending_label[2] <= 2:
            category_column, category, _ = pending_label
            # The heading labels this unlabeled value row; it is a leaf, not a
            # level for the rows that follow.
            if stack and stack[-1].row == pending_label[2] and stack[-1].text == category:
                consumed = stack.pop()
                stack_for_leaf = [*stack, consumed]
        elif table_heading:
            category_column, category = 1, table_heading
        else:
            category_column, category = 1, f"Unlabeled value (row {row})"
        if _looks_like_note(category):
            continue

        for column, text in label_candidates[:-1]:
            if category.casefold().startswith(text.casefold()):
                continue
            push(new_heading(row, column, text))
        if leaf_key is None:
            if label_candidates:
                leaf_key = _label_key(worksheet, row, category_column, category, True)
            else:
                leaf_key = (category_column, float("inf"), 0, 2)
        leaf_depths[row] = leaf_key[:3]
        closed = _closed_level(stack, category)
        if (
            closed is None and category.casefold().startswith("subtotal,")
            and stack and stack[-1].key == leaf_key and stack[-1].mode == "nested"
        ):
            # An outdented subtotal can repeat another group's caption
            # verbatim. Keep it with the group whose indented rows it closes.
            closed = len(stack) - 1
        if closed is None and (label_candidates or joined_prefix):
            _place_leaf(stack, leaf_key)
        if stack_for_leaf is not None:
            levels = stack_for_leaf
        elif closed is not None:
            levels = stack[: closed + 1]
        else:
            levels = list(stack)
        category_path = _stack_path(table_heading, levels, category)
        if closed is not None:
            del stack[closed:]
        label_cells = [item for item in text_cells if item[0] < period_start_column]
        if label_cells and not label_candidates:
            # A value row labeled only by a unit ("Millions of adults") also
            # sets the unit for the rows that follow, as a unit line would.
            current_unit = _row_unit(label_cells) or current_unit
        unit_declared = False
        last_data_row = row
        explicit_unit = _row_unit(label_cells) or (
            _row_unit([(0, joined_prefix)]) if joined_prefix else None
        )
        if (
            explicit_unit
            and explicit_unit.lower().startswith("number of")
            and re.match(r"(?:billions|millions|thousands) of (?!dollars)", current_unit.lower())
        ):
            # "Number of Insured People" in a table of millions of people is a
            # scaled count, not a raw number.
            explicit_unit = None
        unit = plan.unit_override(row) or explicit_unit or _unit_for_category(category_path, current_unit)
        row_basis = basis_by_row.get(row, "")
        period_override = plan.period_override(row)
        declared = _period_declaration([(0, category)]) if len(observations) == 1 else None
        relabeled = bool(
            declared and declared[1] == declared[2] and observations[0][0].start_year != declared[1]
        )
        if relabeled:
            # A lone value labeled "Estimated Surplus Entering Fiscal Year 2022"
            # belongs to the named year, not the header above its cell.
            period_type, year, _, label = declared
            observations = [
                (replace(observations[0][0], period_type=period_type, start_year=year, end_year=year, label=label),
                 *observations[0][1:])
            ]
            period_override = period_override or period_type
        observed_columns = {item[0].column for item in observations}
        missing = [
            (period, None, "", "", "")
            for period in current_periods
            if period.column in window and period.column not in observed_columns and not relabeled
        ]
        for period, value, value_marker, value_note, unit_override in sorted(
            [*observations, *missing], key=lambda item: item[0].column
        ):
            if period.period_type in {"cumulative_fiscal_years", GROWTH_PERIOD_TYPE}:
                period_type = period.period_type
            elif period_override:
                period_type = period_override
            else:
                period_type = _resolved_period_type(period, row_basis, category_path)
            value_status = ""
            if value is None and NOT_REPORTED_MARKER_RE.match(value_marker):
                if period.period_type == "cumulative_fiscal_years" and period.column not in window and (
                    period_override or _period_type_for_row(row_basis or plan.period_type, category_path)
                ) != "fiscal_year":
                    # "n.a." under a multiyear budget total on a calendar-year
                    # row says the span does not apply to that row.
                    continue
                value_status = "not_reported"
            if value is None and not value_marker:
                # A configured budget-window cell the source leaves blank or
                # prints as "n.a.".  It is emitted so every year is present.
                value_status = "not_reported"
                source_text = _to_text(worksheet.cell(row=row, column=period.column).value)
                if NOT_AVAILABLE_RE.match(source_text):
                    value_marker = source_text
                    value_note = marker_definitions.get("n.a.", "")
            records.append(
                _record(
                    plan=plan,
                    category=category,
                    category_path=category_path,
                    period_type=period_type,
                    start_year=period.start_year,
                    end_year=period.end_year,
                    period_label=period.label,
                    value=value,
                    unit=plan.unit_override(row) or unit_override or unit,
                    row=row,
                    column=period.column,
                    value_marker=value_marker,
                    value_note=value_note,
                    value_status=value_status,
                )
            )
            if closed is not None:
                # "All Disabled Workers" and "Total, X" summarize the group
                # they close.
                records[-1]["is_total"] = "true"
                closing_rows.add(row)
        pending_label = None
    if parent_by_heading:
        raise ValueError(f"{plan.workbook} / {plan.sheet}: expected headings not found at rows {sorted(parent_by_heading)}")
    _apply_aggregate_flags(records, leaf_depths, closing_rows)
    return records


def _column_heading(worksheet, row: int, column: int) -> str:
    """Find the nearest text header above a value in a nonstandard table."""

    for candidate_row in range(row - 1, max(0, row - 12), -1):
        text = _to_text(worksheet.cell(candidate_row, column).value)
        if text and _is_meaningful_text(text) and _parse_number(text) is None:
            return text
    return ""


def _generic_column_contexts(worksheet, first_data_row: int, max_column: int) -> dict[int, str]:
    """Build scenario/estimate labels for columns in comparison-style tables."""

    # Text merged across three or more columns titles a whole panel rather
    # than one estimate column.
    panel_titles = {
        (merged.min_row, merged.min_col)
        for merged in worksheet.merged_cells.ranges
        if merged.max_col - merged.min_col >= 2
    }
    contexts: dict[int, str] = {}
    for column in range(1, max_column + 1):
        parts: list[str] = []
        for row in range(1, first_data_row):
            if (row, column) in panel_titles:
                continue
            text = _to_text(worksheet.cell(row, column).value)
            lowered = text.lower()
            # Column headers such as "September 2017 / Projection" name the
            # estimate vintage, so month-year text is kept here even though it
            # is a release-date stamp elsewhere; stray numbers are not labels.
            if not text or len(text) > 80 or _parse_number(text) is not None:
                continue
            if not _is_meaningful_text(text) and not MONTH_YEAR_RE.fullmatch(lowered):
                continue
            if _extract_unit_declaration(text) or _period_declaration([(column, text)]):
                continue
            if any(
                phrase in lowered
                for phrase in (
                    "congressional budget office",
                    "baseline projections",
                    "selected categories",
                    "table ",
                )
            ):
                continue
            if text.casefold() not in {part.casefold() for part in parts}:
                parts.append(text.replace("\n", " "))
        if parts:
            contexts[column] = " ".join(parts[-2:])
    return contexts


def _generic_column_periods(worksheet, first_data_row: int) -> dict[int, tuple[str, int, int, str]]:
    """Read year or year-range headers that span comparison columns.

    Comparison tables put a year such as ``2019`` (or a span such as
    ``2019-2028``) in a merged cell above several estimate columns.  A single
    year takes the row's plan period type.  A span is a cumulative total on
    fiscal-year rows; otherwise (for example, average coverage over a
    period) it is kept as an explicit ``unmapped`` range.
    """

    spans: dict[tuple[int, int], tuple[int, int]] = {}
    for merged in worksheet.merged_cells.ranges:
        spans[(merged.min_row, merged.min_col)] = (merged.min_col, merged.max_col)
    periods: dict[int, tuple[str, int, int, str]] = {}
    for row in range(1, first_data_row):
        for column in range(1, min(_sheet_width(worksheet), 200) + 1):
            value = worksheet.cell(row=row, column=column).value
            year = _exact_year(value)
            if year is not None:
                period = ("", year, year, str(year))
            else:
                match = re.fullmatch(
                    r"\s*((?:19|20)\d{2})\s*[-–—]\s*((?:19|20)\d{2})\s*", _to_text(value)
                )
                if not match or int(match.group(1)) >= int(match.group(2)):
                    continue
                start, end = int(match.group(1)), int(match.group(2))
                first, last = spans.get((row, column), (column, column))
                # "Average Insurance Coverage Over the Period" beneath the span
                # makes each value a period average rather than a sum.
                averaged = any(
                    re.search(r"\baverage\b", _to_text(worksheet.cell(below, covered).value), re.IGNORECASE)
                    for below in range(row + 1, first_data_row)
                    for covered in range(first, last + 1)
                )
                period = (PERIOD_AVERAGE_TYPE if averaged else "unmapped", start, end, f"{start}-{end}")
            first, last = spans.get((row, column), (column, column))
            for covered in range(first, last + 1):
                periods[covered] = period
    return periods


def _records_from_generic_table(worksheet, plan: SheetPlan) -> list[dict]:
    """Represent nonstandard included sheets without inventing annual semantics.

    Every emitted measure retains its exact source coordinate.  A leading year
    key is used when present; otherwise the period is explicitly ``unmapped``.
    """

    first_row = plan.first_data_row or plan.header_end_row + 1
    max_column = min(_sheet_width(worksheet), 200)
    current_unit = plan.unit
    current_period: tuple[str, int, int, str] | None = None
    section_by_column: dict[int, str] = {}
    inline_by_column: dict[int, str] = {}
    records: list[dict] = []
    column_contexts = _generic_column_contexts(worksheet, first_row, max_column)
    column_periods = _generic_column_periods(worksheet, first_row)
    marker_definitions = _marker_definitions(worksheet)
    in_note_block = False
    sections: list[tuple[int, int, str]] = []
    value_columns = tuple(range(2, max_column + 1))
    for first, last in plan.comparison_sections:
        heading = _to_text(worksheet.cell(first, 1).value).replace(" / ", "/")
        if not heading or last > worksheet.max_row or any(
            _parse_number(worksheet.cell(first, col).value) is not None
            or _marker_for_cell(worksheet.cell(first, col).value, marker_definitions)
            for col in value_columns
        ):
            raise ValueError(f"{plan.workbook} / {plan.sheet}: invalid comparison section {first}-{last}")
        sections.append((first, last, heading))
    panel_rows: dict[int, dict[int, str]] = defaultdict(dict)
    for span in worksheet.merged_cells.ranges:
        if 1 < span.min_col < span.max_col and span.min_row == span.max_row:
            caption = _to_text(worksheet.cell(span.min_row, span.min_col).value).replace(" / ", "/")
            if _extract_unit_declaration(caption):
                for col in range(span.min_col, span.max_col + 1):
                    panel_rows[span.min_row][col] = caption
    panels: dict[int, str] = {}

    for row in range(1, worksheet.max_row + 1):
        text_cells = _row_text_cells(worksheet, row, max_column)
        if row >= first_row and _begins_note_block(text_cells):
            in_note_block = True
            continue
        if in_note_block:
            continue
        detected_unit = _row_unit(text_cells)
        if detected_unit:
            current_unit = detected_unit
        declared_period = _period_declaration(text_cells)
        if declared_period:
            current_period = declared_period
        if row in panel_rows:
            panels = panel_rows[row]
            section_by_column.clear()
            inline_by_column.clear()
            continue
        if row < first_row:
            continue

        numeric_cells: list[tuple[int, float | None]] = [
            (column, value)
            for column in range(1, max_column + 1)
            if (value := _parse_number(worksheet.cell(row=row, column=column).value)) is not None
        ]
        cell_markers: dict[int, tuple[str, str]] = {}
        label_columns = [
            column for column, text in text_cells if _parse_number(text) is None and _marker_for_cell(text, {}) is None
        ]
        if numeric_cells or label_columns:
            for column in range(max(label_columns, default=0) + 1, max_column + 1):
                marker = _marker_for_cell(worksheet.cell(row, column).value, marker_definitions)
                if marker is not None:
                    cell_markers[column] = marker
        if numeric_cells or any(not NOT_REPORTED_MARKER_RE.match(m) for m, _ in cell_markers.values()):
            numeric_cells = sorted([*numeric_cells, *((column, None) for column in cell_markers)])
        if not numeric_cells:
            if not sections:
                headings = _heading_candidates(text_cells, max_column + 1)
                if headings:
                    _update_sections(section_by_column, headings)
                    inline_by_column.clear()
            continue

        leading_year: tuple[int, int] | None = None
        for column, _ in numeric_cells:
            year = _exact_year(worksheet.cell(row=row, column=column).value)
            if year is not None and column <= 3:
                leading_year = (column, year)
                break

        for column, value in numeric_cells:
            if leading_year and column == leading_year[0]:
                continue
            labels = [
                item
                for item in text_cells
                if item[0] < column
                and _parse_number(item[1]) is None
                and not _marker_for_cell(item[1], {})
                and not NOT_AVAILABLE_RE.match(item[1])
            ]
            if labels:
                category_column, category = labels[-1]
            else:
                header = _column_heading(worksheet, row, column)
                category_column = column
                category = header or f"Unlabeled value (row {row}, column {column})"
            if _looks_like_note(category):
                continue
            if sections:
                parents = [heading for first, last, heading in sections if first < row <= last]
                category_path = " / ".join([*parents, category])
            else:
                if len(labels) > 1:
                    _update_sections(inline_by_column, labels[:-1])
                category_path = _combined_category_path(section_by_column, inline_by_column, category, category_column)
            if leading_year:
                period_type = _period_type_for_row("fiscal_year", category_path)
                start_year = end_year = leading_year[1]
                period_label = str(leading_year[1])
            elif column in column_periods:
                period_type, start_year, end_year, period_label = column_periods[column]
                row_type = plan.period_override(row) or plan.period_type
                if not period_type:
                    period_type = row_type
                elif row_type == "fiscal_year":
                    # A span on a fiscal-year row is a cumulative budget total.
                    period_type = "cumulative_fiscal_years"
            elif current_period:
                period_type, start_year, end_year, period_label = current_period
            else:
                period_type = "unmapped"
                start_year = end_year = None
                period_label = "Not identified in source headers"
            column_context = column_contexts.get(column, "")
            if sections and column_context:
                # The estimate qualifies the whole comparison column, not just its innermost leaf.
                category_path = f"{column_context} / {category_path}"
            elif column_context and column_context.casefold() not in category_path.casefold():
                parents = category_path.split(" / ")[:-1]
                category_path = " / ".join([*parents, column_context, category])
            if column in panels:
                category_path = f"{panels[column]} / {category_path}"
            records.append(
                _record(
                    plan=plan,
                    category=category,
                    category_path=category_path,
                    period_type=period_type,
                    start_year=start_year,
                    end_year=end_year,
                    period_label=period_label,
                    value=value,
                    unit=_unit_for_category(category_path, current_unit),
                    row=row,
                    column=column,
                    value_marker=cell_markers.get(column, ("", ""))[0],
                    value_note=cell_markers.get(column, ("", ""))[1],
                    value_status=(
                        "not_reported"
                        if column in cell_markers and NOT_REPORTED_MARKER_RE.match(cell_markers[column][0])
                        else ""
                    ),
                )
            )
    return records


def _published_percent(cell, value: float) -> float:
    """Excel's percentage operator scales the stored number, unlike a literal '%'."""

    sections = re.sub(r'"[^"]*"|\\.|_.|\*.', "", cell.number_format).split(";")
    index = 1 if value < 0 and len(sections) > 1 else 2 if value == 0 and len(sections) > 2 else 0
    if isinstance(cell.value, (int, float)) and "%" in sections[index]:
        return float(Decimal(str(value)) * 100)
    return value


def _records_for_sheet(worksheet, plan: SheetPlan) -> tuple[list[dict], str | None]:
    plan = replace(plan, sheet=worksheet.title)
    blocks = _period_blocks(worksheet, plan)
    warning = None
    if blocks:
        if plan.comparison_sections:
            raise ValueError(f"{plan.workbook} / {plan.sheet}: expected a comparison table")
        records = _records_from_period_table(worksheet, plan, blocks)
    else:
        if plan.heading_parents:
            raise ValueError(f"{plan.workbook} / {plan.sheet}: configured heading parents require a period table")
        records = _records_from_generic_table(worksheet, plan)
        if records and all(record["period_type"] != "unmapped" for record in records):
            warning = "nonstandard comparison layout; used coordinate-preserving comparison parser"
        else:
            warning = "no coordinated period header; used coordinate-preserving generic parser"
    if plan.unnamed_groups:
        rows = {r["source_row"] for r in records}
        for first, last in plan.unnamed_groups:
            if first not in rows or last not in rows:
                raise ValueError(f"{plan.workbook} / {plan.sheet}: missing data at unnamed group boundary {first}-{last}")
        for record in records:
            group = plan.unnamed_group(record["source_row"])
            if group:
                path = " / ".join([*_parent_parts(record), group, record["category"]])
                record["category_path"] = path
                if record["program_id"] == "51317":
                    record.update(_usda_hierarchy(path, record["category"]))
    for record in records:
        if record["source_row"] in plan.total_rows:
            record["is_total"] = "true"
        elif record["source_row"] in plan.non_total_rows:
            record["is_total"] = "false"
        if record["unit"].startswith("Percent") and record["value_status"] == "reported":
            cell = worksheet.cell(record["source_row"], record["source_column"])
            record["value"] = _published_percent(cell, record["value"])
    return records, warning


def run_transform(
    parse_plan_path: Path = PARSE_PLANS_DIR,
    input_dir: Path = Path("data/raw"),
    output_dir: Path = Path("data/processed"),
    slice_name: str = "health",
) -> int:
    if slice_name not in SLICE_CHOICES:
        raise ValueError(f"Unsupported slice: {slice_name}")
    plans = [plan for plan in _read_plan(parse_plan_path) if plan.include and _in_slice(plan, slice_name)]
    records_by_dataset: dict[str, list[dict]] = defaultdict(list)
    workbook_by_dataset: dict[str, str] = {}
    errors: list[str] = []
    warnings: list[str] = []

    plans_by_workbook: dict[str, list[SheetPlan]] = defaultdict(list)
    for plan in plans:
        plans_by_workbook[plan.workbook].append(plan)
        workbook_by_dataset.setdefault(plan.output_dataset, plan.workbook)

    for workbook_name, workbook_plans in plans_by_workbook.items():
        workbook_path = input_dir / workbook_name
        if not workbook_path.exists():
            for plan in workbook_plans:
                _append_error(errors, plan.workbook, plan.sheet, "workbook not found")
            continue
        # Rich text is loaded so superscript footnote markers can be removed
        # from labels rather than fused onto them ("TRICARE for Lifea").
        workbook = load_workbook(workbook_path, data_only=True, rich_text=True)
        try:
            for plan in workbook_plans:
                actual_sheet = _find_sheet(workbook.sheetnames, plan.sheet)
                if actual_sheet is None:
                    _append_error(errors, plan.workbook, plan.sheet, "sheet not found")
                    continue
                worksheet = workbook[actual_sheet]
                if is_hidden_sheet(worksheet):
                    _append_error(errors, plan.workbook, plan.sheet, "sheet is hidden in the source workbook")
                    continue
                clear_hidden_cells(worksheet)
                mark_plain_label_markers(worksheet)
                flatten_rich_text(worksheet)
                sheet_records, warning = _records_for_sheet(worksheet, plan)
                records_by_dataset[plan.output_dataset].extend(sheet_records)
                if warning:
                    warnings.append(f"{plan.workbook}\t{plan.sheet}\t{warning}")
                if not sheet_records:
                    _append_error(errors, plan.workbook, plan.sheet, "no data rows parsed")
        finally:
            workbook.close()

    output_dir.mkdir(parents=True, exist_ok=True)
    if slice_name == "all":
        for existing_csv in output_dir.rglob("*.csv"):
            existing_csv.unlink()
    for dataset, rows in records_by_dataset.items():
        output_path = get_output_path(
            output_dir,
            workbook=workbook_by_dataset[dataset],
            output_dataset=dataset,
        )
        _write_dataset(output_path, rows)

    error_path = output_dir / "parse_errors.log"
    error_body = "\n".join(errors)
    if errors:
        error_body += "\n"
    error_path.write_text(error_body, encoding="utf-8")
    warning_path = output_dir / "parse_warnings.log"
    warning_body = "\n".join(warnings)
    if warnings:
        warning_body += "\n"
    warning_path.write_text(warning_body, encoding="utf-8")
    print(
        f"Transform complete. slice={slice_name}, datasets={len(records_by_dataset)}, "
        f"rows={sum(len(rows) for rows in records_by_dataset.values())}, "
        f"errors={len(errors)}, warnings={len(warnings)}"
    )
    return 1 if errors else 0


def parse_args() -> argparse.Namespace:
    parser = argparse.ArgumentParser(description="Transform CBO baseline workbooks into tidy CSV datasets.")
    parser.add_argument("--parse-plan", type=Path, default=PARSE_PLANS_DIR)
    parser.add_argument("--input-dir", type=Path, default=Path("data/raw"))
    parser.add_argument("--output-dir", type=Path, default=Path("data/processed"))
    parser.add_argument("--slice", dest="slice_name", choices=SLICE_CHOICES, default="health")
    return parser.parse_args()


def main() -> int:
    args = parse_args()
    return run_transform(
        parse_plan_path=args.parse_plan,
        input_dir=args.input_dir,
        output_dir=args.output_dir,
        slice_name=args.slice_name,
    )


if __name__ == "__main__":
    raise SystemExit(main())
