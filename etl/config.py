"""Repository paths and dataset registry helpers.

``etl.config`` is the Python-facing configuration API.  The curated dataset
metadata lives in ``config/datasets.yml`` and the workbook-specific parsing
instructions live in ``config/parse_plans/``.
"""

from __future__ import annotations

import re
from dataclasses import dataclass
from functools import lru_cache
from pathlib import Path

import yaml


REPO_ROOT = Path(__file__).resolve().parent.parent
CONFIG_DIR = REPO_ROOT / "config"
DATASETS_FILE = CONFIG_DIR / "datasets.yml"
PARSE_PLANS_DIR = CONFIG_DIR / "parse_plans"
RAW_DIR = REPO_ROOT / "data" / "raw"
PROCESSED_DIR = REPO_ROOT / "data" / "processed"
SCHEMAS_DIR = REPO_ROOT / "schemas"
CATALOG_PATH = REPO_ROOT / "catalog.json"
REVIEW_DOCS_DIR = REPO_ROOT / "internal_review" / "docs"
INSPECTION_REPORT = REVIEW_DOCS_DIR / "inspection_report.md"
VERIFICATION_REPORT = REVIEW_DOCS_DIR / "verification_report.md"


@dataclass(frozen=True)
class DatasetConfig:
    """Stable metadata for one logical CBO baseline-detail dataset."""

    key: str
    program_id: str
    title: str
    source_url: str
    schema_family: str = "baseline_detail"


@lru_cache(maxsize=None)
def load_datasets(path: Path = DATASETS_FILE) -> dict[str, DatasetConfig]:
    """Load and validate the logical dataset registry."""

    payload = yaml.safe_load(path.read_text(encoding="utf-8")) or {}
    entries = payload.get("datasets", {})
    if not isinstance(entries, dict):
        raise ValueError(f"Expected a 'datasets' mapping in {path}")

    datasets: dict[str, DatasetConfig] = {}
    program_ids: set[str] = set()
    for key, entry in entries.items():
        if not isinstance(entry, dict):
            raise ValueError(f"Dataset {key!r} in {path} must be a mapping")
        program_id = str(entry.get("program_id", "")).strip()
        title = str(entry.get("title", "")).strip()
        source_url = str(entry.get("source_url", "")).strip()
        schema_family = str(entry.get("schema_family", "baseline_detail")).strip()
        if not program_id or not title or not source_url:
            raise ValueError(f"Dataset {key!r} is missing program_id, title, or source_url")
        if program_id in program_ids:
            raise ValueError(f"Duplicate program_id {program_id!r} in {path}")
        program_ids.add(program_id)
        datasets[key] = DatasetConfig(
            key=key,
            program_id=program_id,
            title=title,
            source_url=source_url,
            schema_family=schema_family,
        )
    return datasets


DATASETS = load_datasets()
DATASETS_BY_PROGRAM_ID = {dataset.program_id: dataset for dataset in DATASETS.values()}


def dataset_for_program_id(program_id: str) -> DatasetConfig | None:
    return DATASETS_BY_PROGRAM_ID.get(str(program_id))


def program_id_from_filename(filename: str) -> str:
    match = re.match(r"^(\d+)", Path(filename).name)
    return match.group(1) if match else ""


def vintage_from_name(value: str) -> str:
    """Return a ``YYYY-MM`` vintage found in a filename or legacy dataset key."""

    match = re.search(r"(20\d{2})[-_](\d{2})(?:\D|$)", str(value))
    return f"{match.group(1)}-{match.group(2)}" if match else ""


def iter_parse_plan_files(path: Path = PARSE_PLANS_DIR) -> list[Path]:
    """Return parse-plan YAML files from either a file or a directory."""

    if path.is_file():
        return [path]
    if path.is_dir():
        return sorted((*path.glob("*.yml"), *path.glob("*.yaml")))
    raise FileNotFoundError(f"Parse plan path does not exist: {path}")


PLAN_PERIOD_TYPES = ("fiscal_year", "calendar_year", "award_year", "school_year", "marketing_year")
_ROW_RANGE_RE = re.compile(r"^\s*(\d+)\s*(?:-\s*(\d+))?\s*$")


class ParsePlanError(ValueError):
    """Raised when a parse-plan file contains an invalid entry."""


@dataclass(frozen=True)
class RowOverride:
    """A curated value that applies to an inclusive range of source rows."""

    first_row: int
    last_row: int
    value: str

    def covers(self, row: int) -> bool:
        return self.first_row <= row <= self.last_row


@dataclass(frozen=True)
class MissingFootnote:
    """A superscript marker the source uses but never defines."""

    row: int
    column: int
    marker: str


@dataclass(frozen=True)
class SheetPlan:
    """Typed parse instructions for one worksheet.

    The same model is consumed by ``etl.transform`` and ``etl.validate`` so the
    two steps cannot read a plan differently.  Optional curated fields resolve
    source layouts that cannot be read reliably from the worksheet alone.
    """

    workbook: str
    sheet: str
    include: bool
    output_dataset: str
    header_end_row: int
    first_data_row: int | None
    year_columns: tuple[int, ...]
    unit: str
    verification_target: str = ""
    verification_include_totals: bool = False
    verification_exempt: bool = False
    verification_exempt_reason: str = ""
    period_type: str = "fiscal_year"
    period_overrides: tuple[RowOverride, ...] = ()
    unit_overrides: tuple[RowOverride, ...] = ()
    period_window: tuple[int, ...] = ()
    label_joins: tuple[tuple[int, int], ...] = ()
    top_level_rows: tuple[int, ...] = ()
    subheading_rows: tuple[int, ...] = ()
    heading_parents: tuple[tuple[int, int], ...] = ()
    comparison_sections: tuple[tuple[int, int], ...] = ()
    unnamed_groups: tuple[tuple[int, int], ...] = ()
    total_rows: tuple[int, ...] = ()
    non_total_rows: tuple[int, ...] = ()
    row_labels: tuple[RowOverride, ...] = ()
    table_notes: tuple[str, ...] = ()
    missing_footnotes: tuple[MissingFootnote, ...] = ()
    notes: tuple[str, ...] = ()
    exclusion_reason: str = ""

    def period_override(self, row: int) -> str:
        return next((item.value for item in self.period_overrides if item.covers(row)), "")

    def unit_override(self, row: int) -> str:
        return next((item.value for item in self.unit_overrides if item.covers(row)), "")

    def row_label(self, row: int) -> str:
        """Return the curated label for a value row the source leaves unlabeled."""

        return next((item.value for item in self.row_labels if item.covers(row)), "")

    def unnamed_group(self, row: int) -> str:
        for first, last in self.unnamed_groups:
            if first <= row <= last:
                if first == last:
                    return f"Source row {first}"
                return f"Source rows {first}-{last}"
        return ""


def header_end_row(header_rows: str) -> int:
    if "-" in header_rows:
        _, end = header_rows.split("-", 1)
        return int(end)
    return int(header_rows)


def _parse_rows(value: object, where: str) -> tuple[int, int]:
    match = _ROW_RANGE_RE.match(str(value))
    if not match:
        raise ParsePlanError(f"{where}: rows must be 'N' or 'N-M', got {value!r}")
    first = int(match.group(1))
    last = int(match.group(2) or first)
    if first < 1 or last < first:
        raise ParsePlanError(f"{where}: invalid row range {value!r}")
    return first, last


def _row_overrides(entries: object, field: str, value_key: str, where: str) -> tuple[RowOverride, ...]:
    if entries is None:
        return ()
    if not isinstance(entries, list):
        raise ParsePlanError(f"{where}: {field} must be a list")
    overrides: list[RowOverride] = []
    for index, entry in enumerate(entries):
        item_where = f"{where}: {field}[{index}]"
        if not isinstance(entry, dict) or "rows" not in entry or value_key not in entry:
            raise ParsePlanError(f"{item_where} must map 'rows' and '{value_key}'")
        first, last = _parse_rows(entry["rows"], item_where)
        value = str(entry[value_key]).strip()
        if not value:
            raise ParsePlanError(f"{item_where}: {value_key} is blank")
        if field == "period_overrides" and value not in PLAN_PERIOD_TYPES:
            raise ParsePlanError(f"{item_where}: unsupported period type {value!r}")
        overrides.append(RowOverride(first, last, value))
    ordered = sorted(overrides, key=lambda item: item.first_row)
    for previous, current in zip(ordered, ordered[1:]):
        if current.first_row <= previous.last_row:
            raise ParsePlanError(f"{where}: {field} ranges overlap at row {current.first_row}")
    return tuple(ordered)


def _int_list(entries: object, field: str, where: str) -> tuple[int, ...]:
    if entries is None:
        return ()
    if not isinstance(entries, list) or not all(isinstance(item, int) and item > 0 for item in entries):
        raise ParsePlanError(f"{where}: {field} must be a list of positive integers")
    if len(set(entries)) != len(entries):
        raise ParsePlanError(f"{where}: {field} contains duplicates")
    return tuple(entries)


def _row_pairs(entries: object, field: str, where: str) -> tuple[tuple[int, int], ...]:
    if entries is None:
        return ()
    if not isinstance(entries, list):
        raise ParsePlanError(f"{where}: {field} must be a list")
    pairs: list[tuple[int, int]] = []
    for index, entry in enumerate(entries):
        if (
            not isinstance(entry, list)
            or len(entry) != 2
            or not all(isinstance(item, int) and item > 0 for item in entry)
            or entry[1] < entry[0]
            or (entry[1] == entry[0] and field != "unnamed_groups")
        ):
            raise ParsePlanError(
                f"{where}: invalid source row pair for {field}[{index}]: {entry!r}"
            )
        pairs.append((entry[0], entry[1]))
    if field == "heading_parents" and len({child for _, child in pairs}) != len(pairs):
        raise ParsePlanError(f"{where}: a heading cannot have more than one parent")
    if field in {"unnamed_groups", "comparison_sections"}:
        ordered = sorted(pairs)
        for i, (start, end) in enumerate(ordered):
            for other_start, other_end in ordered[i + 1:]:
                if other_start > end:
                    break
                if field == "unnamed_groups" or other_start == start or other_end > end:
                    raise ParsePlanError(f"{where}: conflicting {field} at rows {start} and {other_start}")
        return tuple(ordered)
    return tuple(pairs)


def _string_list(entries: object, field: str, where: str) -> tuple[str, ...]:
    if entries is None:
        return ()
    if not isinstance(entries, list) or not all(isinstance(item, str) and item.strip() for item in entries):
        raise ParsePlanError(f"{where}: {field} must be a list of non-empty strings")
    return tuple(" ".join(item.split()) for item in entries)


def _missing_footnotes(entries: object, where: str) -> tuple[MissingFootnote, ...]:
    if entries is None:
        return ()
    if not isinstance(entries, list):
        raise ParsePlanError(f"{where}: missing_footnotes must be a list")
    footnotes: list[MissingFootnote] = []
    for index, entry in enumerate(entries):
        if (
            not isinstance(entry, dict)
            or not isinstance(entry.get("row"), int)
            or not isinstance(entry.get("column"), int)
            or not re.fullmatch(r"[a-z]", str(entry.get("marker", "")))
        ):
            raise ParsePlanError(
                f"{where}: missing_footnotes[{index}] must map row, column, and a single-letter marker"
            )
        footnotes.append(MissingFootnote(entry["row"], entry["column"], entry["marker"]))
    return tuple(footnotes)


def _sheet_plan(workbook: str, entry: dict, where: str) -> SheetPlan:
    if not isinstance(entry, dict) or not entry.get("sheet"):
        raise ParsePlanError(f"{where}: sheet entry must name a sheet")
    where = f"{where} / {entry['sheet']}"
    include = bool(entry.get("include"))
    reason = entry.get("exclusion_reason", "")
    if not isinstance(reason, str) or (include and reason.strip()):
        raise ParsePlanError(f"{where}: exclusion_reason must be text and applies only to excluded sheets")
    output_dataset = entry.get("output_dataset") or ""
    if include and not output_dataset:
        raise ParsePlanError(f"{where}: included sheets need an output_dataset")
    try:
        header_end = header_end_row(str(entry.get("header_rows", "1-1")))
    except ValueError as exc:
        raise ParsePlanError(f"{where}: invalid header_rows") from exc
    period_type = str(entry.get("period_type") or "fiscal_year").strip()
    if period_type not in PLAN_PERIOD_TYPES:
        raise ParsePlanError(f"{where}: unsupported period_type {period_type!r}")
    first_data_row = entry.get("first_data_row")
    if first_data_row is not None and (not isinstance(first_data_row, int) or first_data_row < 1):
        raise ParsePlanError(f"{where}: first_data_row must be a positive integer")
    notes = entry.get("notes") or []
    total_rows = _int_list(entry.get("total_rows"), "total_rows", where)
    non_total_rows = _int_list(entry.get("non_total_rows"), "non_total_rows", where)
    if set(total_rows).intersection(non_total_rows):
        raise ParsePlanError(f"{where}: total_rows and non_total_rows overlap")
    return SheetPlan(
        workbook=workbook,
        sheet=str(entry["sheet"]),
        include=include,
        output_dataset=str(output_dataset),
        header_end_row=header_end,
        first_data_row=first_data_row,
        year_columns=_int_list(entry.get("year_columns"), "year_columns", where),
        unit=str(entry.get("unit") or "").strip(),
        verification_target=str(entry.get("verification_target") or ""),
        verification_include_totals=bool(entry.get("verification_include_totals", False)),
        verification_exempt=bool(entry.get("verification_exempt", False)),
        verification_exempt_reason=str(entry.get("verification_exempt_reason") or "").strip(),
        period_type=period_type,
        period_overrides=_row_overrides(entry.get("period_overrides"), "period_overrides", "period_type", where),
        unit_overrides=_row_overrides(entry.get("unit_overrides"), "unit_overrides", "unit", where),
        period_window=_int_list(entry.get("period_window"), "period_window", where),
        label_joins=_row_pairs(entry.get("label_joins"), "label_joins", where),
        top_level_rows=_int_list(entry.get("top_level_rows"), "top_level_rows", where),
        subheading_rows=_int_list(entry.get("subheading_rows"), "subheading_rows", where),
        heading_parents=_row_pairs(entry.get("heading_parents"), "heading_parents", where),
        comparison_sections=_row_pairs(entry.get("comparison_sections"), "comparison_sections", where),
        unnamed_groups=_row_pairs(entry.get("unnamed_groups"), "unnamed_groups", where),
        total_rows=total_rows,
        non_total_rows=non_total_rows,
        row_labels=_row_overrides(entry.get("row_labels"), "row_labels", "label", where),
        table_notes=_string_list(entry.get("table_notes"), "table_notes", where),
        missing_footnotes=_missing_footnotes(entry.get("missing_footnotes"), where),
        notes=tuple(str(note) for note in notes) if isinstance(notes, list) else (),
        exclusion_reason=reason.strip(),
    )


def load_sheet_plans(path: Path = PARSE_PLANS_DIR) -> list[SheetPlan]:
    """Load and validate every sheet entry in the parse-plan file or directory."""

    plans: list[SheetPlan] = []
    for plan_file in iter_parse_plan_files(path):
        payload = yaml.safe_load(plan_file.read_text(encoding="utf-8")) or {}
        workbooks = payload.get("workbooks", [])
        if not isinstance(workbooks, list):
            raise ParsePlanError(f"{plan_file.name}: 'workbooks' must be a list")
        for workbook_entry in workbooks:
            workbook = str(workbook_entry.get("workbook") or "")
            if not workbook:
                raise ParsePlanError(f"{plan_file.name}: workbook entry is missing its filename")
            for sheet_entry in workbook_entry.get("sheets", []) or []:
                plans.append(_sheet_plan(workbook, sheet_entry, f"{plan_file.name} / {workbook}"))
    return plans


def validate_parse_plans(path: Path = PARSE_PLANS_DIR, raw_dir: Path | None = RAW_DIR) -> int:
    """Pipeline step: reject malformed parse plans before anything is transformed."""

    try:
        plans = load_sheet_plans(path)
    except ParsePlanError as exc:
        print(f"Parse-plan validation failed: {exc}")
        return 1
    errors: list[str] = []
    seen: set[tuple[str, str]] = set()
    for plan in plans:
        key = (plan.workbook, plan.sheet)
        if key in seen:
            errors.append(f"{plan.workbook} / {plan.sheet}: duplicate sheet entry")
        seen.add(key)
        if not plan.include:
            continue
        if raw_dir is not None and raw_dir.exists() and not (raw_dir / plan.workbook).exists():
            errors.append(f"{plan.workbook}: workbook listed in parse plan is missing from {raw_dir}")
        if plan.period_window and plan.year_columns and not set(plan.period_window) >= set(plan.year_columns):
            errors.append(f"{plan.workbook} / {plan.sheet}: period_window omits planned year columns")
    for error in errors:
        print(f"Parse-plan validation failed: {error}")
    print(f"Parse-plan validation complete. sheets={len(plans)}, errors={len(errors)}")
    return 1 if errors else 0


def get_output_path(
    output_dir: Path,
    *,
    workbook: str,
    output_dataset: str,
) -> Path:
    """Return the canonical processed path for a source workbook release.

    Registered datasets use ``<dataset>/baseline_<YYYY-MM>.csv``.  The flat
    legacy location remains as a fallback for synthetic or unregistered inputs.
    """

    program_id = program_id_from_filename(workbook)
    dataset = dataset_for_program_id(program_id)
    # Curated parse-plan output keys include the release vintage. Synthetic or
    # ad-hoc output keys without a vintage retain the legacy flat-file path.
    vintage = vintage_from_name(output_dataset)
    if dataset is not None and vintage:
        return output_dir / dataset.key / f"baseline_{vintage}.csv"
    return output_dir / f"{output_dataset}.csv"
