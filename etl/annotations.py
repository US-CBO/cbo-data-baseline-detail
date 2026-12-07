from __future__ import annotations

"""Extract source footnotes, footnote bindings, and table notes.

CBO workbooks store footnote markers as superscript-formatted rich-text runs.
This module deliberately relies on that formatting instead of guessing from
ordinary trailing letters.  A marker is paired with the nearest following
definition carrying the same letter, which supports worksheets that restart
their footnote alphabet for each table.

Each footnote definition is reported once.  The category paths a footnote
applies to are reported separately as bindings, and unlettered notes printed
below the table (for example "Components may not sum to totals because of
rounding.") are reported as table notes.
"""

import re
from datetime import date, datetime
from collections import defaultdict
from dataclasses import dataclass, field, replace
from pathlib import Path
from typing import Iterable

from openpyxl import load_workbook
from openpyxl.cell.rich_text import CellRichText
from openpyxl.utils.cell import range_boundaries


# The marker punctuation must be followed by a space or the end of the cell,
# so "P.L. 117-169" does not read as footnote "p".
FOOTNOTE_START_RE = re.compile(r"^\s*([a-z])\s*[.)\]:-](?=\s|$)\s*(.*?)\s*$", re.IGNORECASE | re.DOTALL)
MARKER_RUN_RE = re.compile(r"[a-z](?:\s*[,;]\s*[a-z])*|[a-z]+", re.IGNORECASE)
MISSING_FOOTNOTE_TEMPLATE = (
    "The source workbook includes superscript marker '{marker}' but does not "
    "provide a corresponding footnote definition on this worksheet."
)
NOT_AVAILABLE_START_RE = re.compile(r"^\s*n\.\s*a\.", re.IGNORECASE)
TABLE_NOTE_BOILERPLATE_RE = re.compile(
    r"^(?:see\s+next\s+page\s+for\s+notes\.?|continued\.?|\(?continued\)?|"
    r"congressional\s+budget\s+office(?:\s+[a-z]+\s+\d{4})?|baseline\s+projections|"
    r"back\s+to\s+table\s+of\s+contents|page\s+\d+(?:\s+of\s+\d+)?)$",
    re.IGNORECASE,
)


@dataclass(frozen=True)
class SuperscriptLabel:
    row: int
    column: int
    raw_label: str
    base_label: str
    markers: tuple[str, ...]


@dataclass(frozen=True)
class FootnoteDefinition:
    row: int
    marker: str
    text: str
    rows: tuple[int, ...] = ()


@dataclass(frozen=True)
class TableNote:
    row: int | None
    text: str


@dataclass(frozen=True)
class ResolvedAnnotation:
    label_row: int
    label_column: int
    raw_label: str
    base_label: str
    marker: str
    note_row: int | None
    variable_note: str


@dataclass(frozen=True)
class ObservationContext:
    source_file: str
    source_sheet: str
    source_row: int
    source_column: int
    category_path: str


@dataclass(frozen=True)
class VariableNote:
    source_file: str
    source_sheet: str
    label_row: int
    label_column: int
    category_path: str
    source_label: str
    marker: str
    variable_note: str
    note_row: int | None = None


@dataclass(frozen=True)
class SheetNotes:
    """Every note printed on one worksheet."""

    annotations: tuple[ResolvedAnnotation, ...]
    footnotes: tuple[FootnoteDefinition, ...]
    table_notes: tuple[TableNote, ...]
    label_rows: dict[str, tuple[int, ...]]


@dataclass
class AnnotationCatalog:
    by_source: dict[tuple[str, str], tuple[ResolvedAnnotation, ...]]
    missing_files: tuple[str, ...] = ()
    missing_sheets: tuple[tuple[str, str], ...] = ()
    footnotes_by_source: dict[tuple[str, str], tuple[FootnoteDefinition, ...]] = field(default_factory=dict)
    table_notes_by_source: dict[tuple[str, str], tuple[TableNote, ...]] = field(default_factory=dict)
    label_rows_by_source: dict[tuple[str, str], dict[str, tuple[int, ...]]] = field(default_factory=dict)

    @property
    def marker_references(self) -> int:
        return sum(len(items) for items in self.by_source.values())

    @property
    def resolved_marker_references(self) -> int:
        return sum(
            1
            for items in self.by_source.values()
            for item in items
            if item.variable_note
        )


def _normalize_text(value: object) -> str:
    if value is None:
        return ""
    return " ".join(str(value).split())


def rich_text_to_plain_text(value: object) -> str:
    """Return a whitespace-normalized string for plain or rich Excel text."""

    if value is None:
        return ""
    if isinstance(value, CellRichText):
        parts: list[str] = []
        for piece in value:
            if isinstance(piece, str):
                parts.append(piece)
            else:
                parts.append(getattr(piece, "text", str(piece)))
        return _normalize_text("".join(parts))
    return _normalize_text(value)


def _markers_from_superscript(text: str) -> list[str]:
    """Parse letter markers from one superscript run.

    In addition to the single or contiguous letters used by the reference CBO
    implementation, source workbooks contain runs such as ``a,b`` and
    ``g,h,i``.  Punctuation-only runs and superscripted numbers are not treated
    as footnote markers.
    """

    cleaned = re.sub(r"\s+", "", text).lower().strip(",;")
    if cleaned.startswith("(") and cleaned.endswith(")"):
        cleaned = cleaned[1:-1]
    if not cleaned or not MARKER_RUN_RE.fullmatch(cleaned):
        return []
    return re.findall(r"[a-z]", cleaned)


def _is_label_text(text: str) -> bool:
    """Whether *text* is long enough to be a label that carries markers.

    Very short cells ("2019", "n.a") are not, except all-caps acronyms such
    as the "DI" trust-fund row.
    """

    return len(text) >= 4 or bool(re.fullmatch(r"[A-Z]{2,3}", text))


def extract_superscript_label(cell) -> SuperscriptLabel | None:
    """Extract a base label and actual superscript letter markers from *cell*."""

    value = cell.value
    if not isinstance(value, CellRichText):
        return None

    base_parts: list[str] = []
    markers: list[str] = []
    for piece in value:
        if isinstance(piece, str):
            base_parts.append(piece)
            continue

        text = getattr(piece, "text", "")
        font = getattr(piece, "font", None)
        if getattr(font, "vertAlign", None) == "superscript":
            parsed = _markers_from_superscript(text)
            if parsed:
                markers.extend(parsed)
            else:
                # Superscript formatting is sometimes applied to alignment-only
                # whitespace.  Preserve any non-marker content in the base label.
                base_parts.append(text)
        else:
            base_parts.append(text)

    base_label = _normalize_text("".join(base_parts))
    if _is_label_text(base_label):
        # Use the same base text as the transform so paths and labels match.
        base_label = _normalize_text(base_label_text(value))
    raw_label = rich_text_to_plain_text(value)
    markers = list(dict.fromkeys(markers))
    if not _is_label_text(base_label) or not markers:
        return None
    return SuperscriptLabel(
        row=cell.row,
        column=cell.column,
        raw_label=raw_label,
        base_label=base_label,
        markers=tuple(markers),
    )


def base_label_text(value: object) -> object:
    """Return *value* with superscript footnote markers removed.

    Rich-text labels are flattened to plain strings so downstream code sees
    "COLA (Percent)" rather than "COLA (Percent)b".  Superscript runs that are
    not letter markers (alignment whitespace, numbers) are kept.  Non-rich
    values are returned unchanged.
    """

    if not isinstance(value, CellRichText):
        return value
    parts: list[str] = []
    for piece in value:
        if isinstance(piece, str):
            parts.append(piece)
            continue
        text = getattr(piece, "text", "")
        font = getattr(piece, "font", None)
        if getattr(font, "vertAlign", None) == "superscript" and _markers_from_superscript(text):
            # A marker between two words separated them; elsewhere it is
            # simply dropped ("TEF^a^, Budget" -> "TEF, Budget").
            parts.append("\x00")
            continue
        parts.append(text)
    joined = re.sub(r"(?<=\w)\x00(?=\w)", " ", "".join(parts)).replace("\x00", "")
    if not _is_label_text(_normalize_text(joined)):
        # Mirrors extract_superscript_label: very short cells are not labels
        # with markers, so keep their full text.
        return rich_text_to_plain_text(value)
    # Preserve leading indentation spaces, which carry hierarchy, but drop the
    # space left behind by a trailing marker.
    leading = joined[: len(joined) - len(joined.lstrip(" "))]
    return leading + " ".join(joined.split())


# Footnote markers typed as plain text at the end of a label rather than as
# superscript runs: "Benefits, Adjusted for Recoveries (f,g)", "DIb,c",
# "Mandatory-for-Discretionary Budget Authoritye, *".
_PAREN_MARKERS_RE = re.compile(r"^(.*?\S)\s*\(\s*([a-z](?:\s*,\s*[a-z])*)\s*\)\s*(\**)$", re.DOTALL)
_STAR_MARKER_RE = re.compile(r"^(.*?\S)\s*(\*+)$", re.DOTALL)


def _plain_marker_split(text: str, letters: set[str], star_defined: bool) -> tuple[str, str, list[str]] | None:
    """Split a label into its base text, marker suffix, and footnote letters.

    A marker is removed only when the worksheet defines it: a lettered
    footnote paragraph for letters, a note beginning with "*" for asterisks.
    The suffix keeps the source spelling, e.g. " (f,g)", without asterisks.
    """

    match = _PAREN_MARKERS_RE.match(text)
    if match:
        found = re.findall(r"[a-z]", match.group(2))
        if set(found) <= letters and (not match.group(3) or star_defined):
            suffix = text[len(match.group(1)) : match.start(3)].rstrip()
            return match.group(1), suffix, found
    match = _STAR_MARKER_RE.match(text)
    if match and star_defined and re.search(r"[A-Za-z]", match.group(1)):
        return match.group(1), "", []
    return None


def mark_plain_label_markers(worksheet) -> None:
    """Turn footnote markers typed as plain text into superscript runs.

    Most CBO labels carry footnote letters as superscripts, which the rest of
    this module relies on.  Some workbooks type the marker into the label
    instead.  Rewriting those labels as rich text lets the same base-label and
    footnote-binding logic apply.  A trailing asterisk is removed outright.
    """

    from openpyxl.cell.rich_text import TextBlock
    from openpyxl.cell.text import InlineFont

    cells = [cell for cell in _worksheet_cells(worksheet) if isinstance(cell.value, str) and cell.value.strip()]
    numeric_rows = {
        cell.row
        for cell in _worksheet_cells(worksheet)
        if isinstance(cell.value, (int, float)) and not isinstance(cell.value, bool)
    }
    first_text: dict[int, tuple[int, str]] = {}
    text_cells: dict[int, int] = defaultdict(int)
    for cell in _worksheet_cells(worksheet):
        if rich_text_to_plain_text(cell.value):
            text_cells[cell.row] += 1
    for cell in cells:
        if cell.row not in first_text or cell.column < first_text[cell.row][0]:
            first_text[cell.row] = (cell.column, cell.value.strip())
    letters = {
        match.group(1)
        for row, (_, text) in first_text.items()
        if row not in numeric_rows
        and (match := FOOTNOTE_START_RE.match(text))
        and match.group(1).islower()
        and not NOT_AVAILABLE_START_RE.match(text)
        and (match.group(2) or text_cells[row] > 1)
    }
    star_defined = any(
        text.startswith("*") and row not in numeric_rows for row, (_, text) in first_text.items()
    )
    if not letters and not star_defined:
        return
    if star_defined:
        for cell in _worksheet_cells(worksheet):
            value = cell.value
            if isinstance(value, CellRichText) and len(value) > 1 and isinstance(value[-1], (str, TextBlock)):
                last = value[-1]
                text = last if isinstance(last, str) else last.text
                font = None if isinstance(last, str) else last.font
                if getattr(font, "vertAlign", None) == "superscript" or not re.fullmatch(r"\s*,?\s*\*+\s*", text):
                    continue
                cell.value = CellRichText(list(value)[:-1])
    for cell in cells:
        raw = cell.value
        text = raw.rstrip()
        stripped = text.strip()
        if len(stripped) < 4 or len(stripped) > 160 or FOOTNOTE_START_RE.match(stripped) or stripped.startswith("*"):
            continue
        split = _plain_marker_split(text, letters, star_defined)
        if split is None:
            continue
        base, suffix, found = split
        if found:
            cell.value = CellRichText([base, TextBlock(InlineFont(vertAlign="superscript"), suffix)])
        else:
            cell.value = base


def flatten_rich_text(worksheet) -> None:
    """Replace every rich-text cell on *worksheet* with its base label in place."""

    for cell in _worksheet_cells(worksheet):
        if isinstance(cell.value, CellRichText):
            cell.value = base_label_text(cell.value)


def hidden_rows(worksheet) -> set[int]:
    """Return the rows the workbook author hid from the published table."""

    return {index for index, dimension in worksheet.row_dimensions.items() if dimension.hidden}


def hidden_columns(worksheet) -> set[int]:
    """Return hidden columns, expanding grouped ``min:max`` column ranges."""

    columns: set[int] = set()
    for dimension in worksheet.column_dimensions.values():
        if dimension.hidden and dimension.min and dimension.max:
            columns.update(range(dimension.min, dimension.max + 1))
    return columns


def clear_hidden_cells(worksheet) -> None:
    """Blank every cell in a hidden row or column, in place.

    CBO workbooks are built from templates whose unused rows and columns are
    hidden rather than deleted: stale prior-vintage values, ``#REF!`` and
    ``#00`` placeholders, and instructions to the author.  None of that is
    part of the published table, so it must not be read as data or notes.
    """

    rows = hidden_rows(worksheet)
    columns = hidden_columns(worksheet)
    if not rows and not columns:
        return
    for cell in list(_worksheet_cells(worksheet)):
        if cell.value is not None and (cell.row in rows or cell.column in columns):
            cell.value = None


def is_hidden_sheet(worksheet) -> bool:
    return getattr(worksheet, "sheet_state", "visible") != "visible"


def _worksheet_cells(worksheet) -> Iterable:
    """Iterate instantiated cells without expanding styled empty ranges."""

    cells = getattr(worksheet, "_cells", None)
    if isinstance(cells, dict):
        return cells.values()
    return (cell for row in worksheet.iter_rows() for cell in row)


def _print_area_last_column(worksheet) -> int | None:
    """Return the right edge of the print area; text beyond it is author scratch."""

    try:
        print_area = worksheet.print_area
    except (AttributeError, ValueError):
        return None
    if not print_area:
        return None
    areas = [print_area] if isinstance(print_area, str) else list(print_area)
    last_column: int | None = None
    for area in areas:
        for part in str(area).split(","):
            reference = part.rsplit("!", 1)[-1].replace("$", "")
            try:
                _, _, max_column, _ = range_boundaries(reference)
            except (TypeError, ValueError):
                return None
            if max_column is None:
                return None
            last_column = max(last_column or 0, max_column)
    return last_column


def _sheet_content(worksheet) -> tuple[list[SuperscriptLabel], dict[int, list[tuple[int, str]]], set[int]]:
    labels: list[SuperscriptLabel] = []
    text_by_row: dict[int, list[tuple[int, str]]] = defaultdict(list)
    numeric_rows: set[int] = set()
    last_print_column = _print_area_last_column(worksheet)

    for cell in _worksheet_cells(worksheet):
        text = rich_text_to_plain_text(cell.value)
        if text and (last_print_column is None or cell.column <= last_print_column):
            text_by_row[cell.row].append((cell.column, text))
        if isinstance(cell.value, (int, float, datetime, date)) and not isinstance(cell.value, bool):
            numeric_rows.add(cell.row)
        label = extract_superscript_label(cell)
        if label is not None:
            labels.append(label)

    for cells in text_by_row.values():
        cells.sort()
    labels.sort(key=lambda item: (item.row, item.column))
    return labels, text_by_row, numeric_rows


def _extract_footnote_definitions(
    text_by_row: dict[int, list[tuple[int, str]]],
    numeric_rows: set[int],
    valid_markers: set[str],
    notes_start_row: int | None = None,
) -> list[FootnoteDefinition]:
    """Extract every source footnote block, including wrapped continuation rows.

    A lettered paragraph is a definition when its letter is used as a marker
    on the sheet, or when it is printed below the last data row
    (*notes_start_row*), where only notes appear.
    """

    pending_row: int | None = None
    pending_marker = ""
    pending_parts: list[str] = []
    pending_rows: list[int] = []
    definitions: list[FootnoteDefinition] = []
    previous_row: int | None = None

    def flush() -> None:
        nonlocal pending_row, pending_marker, pending_parts, pending_rows
        if pending_row is not None and pending_parts:
            definitions.append(
                FootnoteDefinition(
                    row=pending_row,
                    marker=pending_marker,
                    text=_normalize_text(" ".join(pending_parts)),
                    rows=tuple(pending_rows),
                )
            )
        pending_row = None
        pending_marker = ""
        pending_parts = []
        pending_rows = []

    for row in sorted(text_by_row):
        if previous_row is not None and row > previous_row + 1:
            flush()
        previous_row = row
        row_cells = text_by_row[row]
        first_text = row_cells[0][1]
        row_text = " ".join(text for _, text in row_cells).strip()
        start = FOOTNOTE_START_RE.match(first_text)
        if start and NOT_AVAILABLE_START_RE.match(first_text):
            start = None
        if start and (
            start.group(1).lower() in valid_markers
            or (notes_start_row is not None and row > notes_start_row)
        ):
            flush()
            marker = start.group(1).lower()
            first_note_part = start.group(2).strip()
            remaining = " ".join(text for _, text in row_cells[1:]).strip()
            pending_row = row
            pending_marker = marker
            pending_parts = [part for part in (first_note_part, remaining) if part]
            pending_rows = [row]
            continue

        if pending_row is None:
            continue
        if (
            row in numeric_rows
            or row_text.casefold().startswith("source:")
            or TABLE_NOTE_BOILERPLATE_RE.match(row_text)
        ):
            flush()
            continue
        pending_parts.append(row_text)
        pending_rows.append(row)

    flush()
    return definitions


def _extract_table_notes(
    text_by_row: dict[int, list[tuple[int, str]]],
    numeric_rows: set[int],
    footnote_rows: set[int],
) -> list[TableNote]:
    """Return unlettered note paragraphs printed below the last data row."""

    if not numeric_rows:
        return []
    last_data_row = max(numeric_rows)
    first_data_row = min(numeric_rows)
    repeated_titles = {
        _normalize_text(" ".join(text for _, text in cells)).casefold()
        for row, cells in text_by_row.items()
        if row < first_data_row
    }
    notes: list[TableNote] = []
    pending_row: int | None = None
    pending_parts: list[str] = []
    previous_row: int | None = None

    def flush() -> None:
        nonlocal pending_row, pending_parts
        if pending_row is not None and pending_parts:
            notes.append(TableNote(row=pending_row, text=_normalize_text(" ".join(pending_parts))))
        pending_row = None
        pending_parts = []

    for row in sorted(item for item in text_by_row if item > last_data_row):
        if previous_row is not None and row > previous_row + 1:
            flush()
        previous_row = row
        if row in footnote_rows:
            flush()
            continue
        row_text = _normalize_text(" ".join(text for _, text in text_by_row[row]))
        if (
            not row_text
            or TABLE_NOTE_BOILERPLATE_RE.match(row_text)
            or row_text.casefold() in repeated_titles
        ):
            flush()
            continue
        if pending_row is None:
            pending_row = row
        pending_parts.append(row_text)
    flush()
    return notes


def _label_rows(worksheet) -> dict[str, tuple[int, ...]]:
    """Map each label's base text (casefolded) to the rows where it appears."""

    rows: dict[str, set[int]] = defaultdict(set)
    for cell in _worksheet_cells(worksheet):
        value = base_label_text(cell.value)
        if isinstance(value, str):
            text = _normalize_text(value).casefold()
            if text:
                rows[text].add(cell.row)
    return {text: tuple(sorted(items)) for text, items in rows.items()}


def extract_sheet_notes(worksheet, value_markers: Iterable[str] = ()) -> SheetNotes:
    """Extract superscript annotations, unique footnotes, and table notes.

    *value_markers* lists letters the processed data prints in place of
    numbers, so their definitions are reported even when no label carries a
    superscript.
    """

    labels, text_by_row, numeric_rows = _sheet_content(worksheet)
    valid_markers = {marker for label in labels for marker in label.markers}
    valid_markers |= {marker.lower() for marker in value_markers if len(marker) == 1 and marker.isalpha()}
    notes_start_row = max(numeric_rows) if numeric_rows else None
    definitions = _extract_footnote_definitions(text_by_row, numeric_rows, valid_markers, notes_start_row)
    footnote_rows = {row for definition in definitions for row in (definition.rows or (definition.row,))}
    table_notes = _extract_table_notes(text_by_row, numeric_rows, footnote_rows)
    annotations = _resolve_annotations(labels, definitions)
    return SheetNotes(
        annotations=annotations,
        footnotes=tuple(definitions),
        table_notes=tuple(table_notes),
        label_rows=_label_rows(worksheet),
    )


def extract_worksheet_annotations(worksheet) -> tuple[ResolvedAnnotation, ...]:
    """Resolve every rich-text marker on a worksheet to its source note text."""

    labels, text_by_row, numeric_rows = _sheet_content(worksheet)
    if not labels:
        return ()
    valid_markers = {marker for label in labels for marker in label.markers}
    definitions = _extract_footnote_definitions(text_by_row, numeric_rows, valid_markers)
    return _resolve_annotations(labels, definitions)


def _resolve_annotations(
    labels: list[SuperscriptLabel],
    definitions: list[FootnoteDefinition],
) -> tuple[ResolvedAnnotation, ...]:
    """Pair each superscript marker with the nearest following definition."""

    definitions_by_marker: dict[str, list[FootnoteDefinition]] = defaultdict(list)
    for definition in definitions:
        definitions_by_marker[definition.marker].append(definition)

    resolved: list[ResolvedAnnotation] = []
    for label in labels:
        for marker in label.markers:
            following = [
                definition
                for definition in definitions_by_marker.get(marker, [])
                if definition.row > label.row
            ]
            definition = min(following, key=lambda item: item.row) if following else None
            resolved.append(
                ResolvedAnnotation(
                    label_row=label.row,
                    label_column=label.column,
                    raw_label=label.raw_label,
                    base_label=label.base_label,
                    marker=marker,
                    note_row=definition.row if definition else None,
                    variable_note=definition.text if definition else "",
                )
            )
    return tuple(resolved)


def _resolve_sheet_name(sheetnames: list[str], requested: str) -> str | None:
    if requested in sheetnames:
        return requested
    requested_stripped = requested.strip()
    for sheet_name in sheetnames:
        if sheet_name.strip() == requested_stripped:
            return sheet_name
    return None


def load_annotation_catalog(
    raw_dir: Path,
    requested_sources: dict[str, set[str]],
    value_markers: dict[tuple[str, str], set[str]] | None = None,
    missing_footnotes: dict[tuple[str, str], set[tuple[int, int, str]]] | None = None,
) -> AnnotationCatalog:
    """Load notes for the source workbook/sheet pairs requested.

    *missing_footnotes* lists, per source sheet, the ``(row, column, marker)``
    superscripts that the parse plan records as having no definition in the
    workbook.  Those references receive an explanatory note instead of being
    reported as unresolved.
    """

    by_source: dict[tuple[str, str], tuple[ResolvedAnnotation, ...]] = {}
    footnotes_by_source: dict[tuple[str, str], tuple[FootnoteDefinition, ...]] = {}
    table_notes_by_source: dict[tuple[str, str], tuple[TableNote, ...]] = {}
    label_rows_by_source: dict[tuple[str, str], dict[str, tuple[int, ...]]] = {}
    missing_files: list[str] = []
    missing_sheets: list[tuple[str, str]] = []
    value_markers = value_markers or {}
    missing_footnotes = missing_footnotes or {}

    for source_file, requested_sheets in sorted(requested_sources.items()):
        workbook_path = raw_dir / source_file
        if not workbook_path.exists():
            missing_files.append(source_file)
            continue
        workbook = load_workbook(
            workbook_path,
            data_only=True,
            read_only=False,
            rich_text=True,
        )
        try:
            for requested_sheet in sorted(requested_sheets):
                actual_sheet = _resolve_sheet_name(workbook.sheetnames, requested_sheet)
                if actual_sheet is None:
                    missing_sheets.append((source_file, requested_sheet))
                    continue
                source = (source_file, requested_sheet)
                clear_hidden_cells(workbook[actual_sheet])
                mark_plain_label_markers(workbook[actual_sheet])
                sheet_notes = extract_sheet_notes(workbook[actual_sheet], value_markers.get(source, ()))
                known_missing = missing_footnotes.get((source_file, requested_sheet.strip()), set())
                by_source[source] = tuple(
                    replace(
                        item,
                        variable_note=MISSING_FOOTNOTE_TEMPLATE.format(marker=item.marker),
                    )
                    if not item.variable_note
                    and (item.label_row, item.label_column, item.marker) in known_missing
                    else item
                    for item in sheet_notes.annotations
                )
                footnotes_by_source[source] = sheet_notes.footnotes
                table_notes_by_source[source] = sheet_notes.table_notes
                label_rows_by_source[source] = sheet_notes.label_rows
        finally:
            workbook.close()

    return AnnotationCatalog(
        by_source=by_source,
        missing_files=tuple(missing_files),
        missing_sheets=tuple(missing_sheets),
        footnotes_by_source=footnotes_by_source,
        table_notes_by_source=table_notes_by_source,
        label_rows_by_source=label_rows_by_source,
    )


JOINED_LABEL_WINDOW = 3


def _annotations_for_context(
    context: ObservationContext,
    annotations: tuple[ResolvedAnnotation, ...],
    label_rows: dict[str, tuple[int, ...]] | None = None,
    continuation_row: int | None = None,
) -> list[ResolvedAnnotation]:
    """Return the superscript annotations that apply to one observation.

    Category paths carry base labels without markers.  A path component binds
    to the nearest preceding source cell with the same base text; the note
    applies only when that cell carries the marker, so a later unmarked reuse
    of a label (for example a second "Annual Subsidy Costs") stays unbound.
    A label joined from two source rows binds to a marker on either part.
    """

    label_rows = label_rows or {}
    components = [part.strip() for part in context.category_path.split(" / ") if part.strip()]
    selected: list[ResolvedAnnotation] = []
    seen: set[tuple[int, int, str]] = set()

    def take(items: Iterable[ResolvedAnnotation]) -> None:
        for item in items:
            key = (item.label_row, item.label_column, item.marker)
            if key not in seen:
                seen.add(key)
                selected.append(item)

    for component in components:
        component_key = _normalize_text(component).casefold()
        candidates = [
            item
            for item in annotations
            if item.label_row <= context.source_row
            and item.base_label.casefold() == component_key
        ]
        if candidates:
            latest_row = max(item.label_row for item in candidates)
            nearest_source_row = max(
                (row for row in label_rows.get(component_key, ()) if row <= context.source_row),
                default=latest_row,
            )
            if nearest_source_row == latest_row:
                latest_column = max(
                    item.label_column for item in candidates if item.label_row == latest_row
                )
                take(
                    item
                    for item in candidates
                    if item.label_row == latest_row and item.label_column == latest_column
                )
            continue
        take(
            item
            for item in annotations
            if context.source_row - JOINED_LABEL_WINDOW <= item.label_row <= context.source_row
            and len(item.base_label) >= 4
            and item.base_label.casefold() != component_key
            and (
                component_key.startswith(item.base_label.casefold() + " ")
                or component_key.endswith(" " + item.base_label.casefold())
            )
        )
        # A declared continuation can complete a leaf or an account heading
        # shared by two measures. Require both printed halves to match.
        if continuation_row is not None:
            for item in annotations:
                suffix = " " + item.base_label.casefold()
                if (
                    item.label_row == continuation_row
                    and component_key.endswith(suffix)
                    and context.source_row in label_rows.get(component_key.removesuffix(suffix), ())
                ):
                    take([item])
    return selected


def match_variable_notes(
    contexts: Iterable[ObservationContext],
    catalog: AnnotationCatalog,
    label_joins: dict[tuple[str, str], dict[int, int]] | None = None,
) -> list[VariableNote]:
    """Bind resolved source annotations to affected dataset category paths."""

    notes: dict[tuple, VariableNote] = {}
    contexts_by_source: dict[tuple[str, str], list[ObservationContext]] = defaultdict(list)
    for context in contexts:
        contexts_by_source[(context.source_file, context.source_sheet)].append(context)

    def add(context: ObservationContext, item: ResolvedAnnotation) -> None:
        note = VariableNote(
            source_file=context.source_file,
            source_sheet=context.source_sheet,
            label_row=item.label_row,
            label_column=item.label_column,
            category_path=context.category_path,
            source_label=item.raw_label,
            marker=item.marker,
            variable_note=item.variable_note,
            note_row=item.note_row,
        )
        key = (
            note.source_file,
            note.source_sheet,
            note.label_row,
            note.label_column,
            note.category_path,
            note.source_label,
            note.marker,
            note.variable_note,
        )
        notes[key] = note

    for source, source_contexts in contexts_by_source.items():
        annotations = catalog.by_source.get(source, ())
        label_rows = catalog.label_rows_by_source.get(source, {})
        joins = (label_joins or {}).get((source[0], source[1].strip()), {})
        matched_references: set[tuple[int, int, str]] = set()
        for context in source_contexts:
            for item in _annotations_for_context(context, annotations, label_rows, joins.get(context.source_row)):
                add(context, item)
                matched_references.add((item.label_row, item.label_column, item.marker))

        # Some source tables put a superscript note on a spanning header that
        # is not represented verbatim in category_path. Bind those headers by
        # their row/column region. The five-row proximity requirement prevents
        # an orphaned label from an unparsed table being applied to a later,
        # unrelated table.
        label_cells = sorted({(item.label_row, item.label_column) for item in annotations})
        for item in annotations:
            reference_key = (item.label_row, item.label_column, item.marker)
            if reference_key in matched_references:
                continue
            next_row = min(
                (
                    row
                    for row, column in label_cells
                    if column == item.label_column and row > item.label_row
                ),
                default=item.note_row or 10**9,
            )
            if item.note_row is not None:
                next_row = min(next_row, item.note_row)
            next_column = min(
                (
                    column
                    for row, column in label_cells
                    if row == item.label_row and column > item.label_column
                ),
                default=10**9,
            )
            candidates = [
                context
                for context in source_contexts
                if item.label_row <= context.source_row < next_row
                and item.label_column <= context.source_column < next_column
            ]
            if not candidates:
                continue
            first_observation_row = min(context.source_row for context in candidates)
            if first_observation_row - item.label_row > 5:
                continue
            for context in candidates:
                add(context, item)
            matched_references.add(reference_key)

        represented = {
            (note.source_label, note.marker, note.variable_note)
            for note in notes.values()
            if (note.source_file, note.source_sheet) == source
        }
        for item in annotations:
            identity = (item.raw_label, item.marker, item.variable_note)
            if identity in represented:
                continue
            source_only = VariableNote(
                source_file=source[0],
                source_sheet=source[1],
                label_row=item.label_row,
                label_column=item.label_column,
                category_path="",
                source_label=item.raw_label,
                marker=item.marker,
                variable_note=item.variable_note,
                note_row=item.note_row,
            )
            key = (
                source_only.source_file,
                source_only.source_sheet,
                source_only.label_row,
                source_only.label_column,
                source_only.category_path,
                source_only.source_label,
                source_only.marker,
                source_only.variable_note,
            )
            notes[key] = source_only
            represented.add(identity)
    return sorted(
        notes.values(),
        key=lambda item: (
            item.source_file,
            item.source_sheet,
            item.label_row,
            item.label_column,
            item.category_path,
            item.marker,
        ),
    )
