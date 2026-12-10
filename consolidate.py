"""Excel Data Consolidation System.

Consolidates part data from multiple Excel workbooks into a single standardized
Excel report with a Consolidated worksheet and a Summary worksheet.
"""

from __future__ import annotations

import argparse
from dataclasses import dataclass
from pathlib import Path
import sys
from typing import Any, Sequence

from openpyxl import load_workbook
from openpyxl.styles import Alignment, Font, PatternFill
from openpyxl.utils import get_column_letter
from openpyxl.worksheet.worksheet import Worksheet
import pandas as pd


CANONICAL_ID_COLUMN = "Part Number"
SOURCES_COLUMN = "Sources"
IDENTIFIER_ALIASES: frozenset[str] = frozenset(
    {
        "Part Number",
        "Part No",
        "Part_Number",
        "PartNumber",
    }
)


class ConsolidationError(Exception):
    """Raised when input files, worksheets, or schemas fail validation."""


@dataclass(frozen=True)
class SourceSpec:
    """Configuration for a single input Excel source.

    Attributes:
        filename: Workbook filename inside the input directory.
        sheet_name: Exact worksheet name to read from the workbook.
        priority: Source precedence rank (lower number means higher priority).
    """

    filename: str
    sheet_name: str
    priority: int


@dataclass(frozen=True)
class SourceStats:
    """Row processing statistics for a single source worksheet."""

    sheet_name: str
    valid_rows: int
    skipped_rows: int


@dataclass
class ConsolidationResult:
    """Output container holding consolidated data, summary metrics, and stats."""

    consolidated_df: pd.DataFrame
    summary_df: pd.DataFrame
    source_stats: list[SourceStats]
    total_skipped_rows: int
    total_unique_parts: int
    multi_source_parts: int


DEFAULT_SOURCES: tuple[SourceSpec, ...] = (
    SourceSpec(filename="parts_master.xlsx", sheet_name="Parts Master", priority=1),
    SourceSpec(filename="image_tracker.xlsx", sheet_name="Image Tracker", priority=3),
    SourceSpec(filename="supplier_details.xlsx", sheet_name="Supplier Details", priority=4),
    SourceSpec(filename="schedule_tracker.xlsx", sheet_name="Schedule Tracker", priority=2),
)


def normalize_identifier(value: Any) -> str | None:
    """Normalize a part identifier to a trimmed string, or None if blank.

    Preserves leading zeros for string values and matches case-sensitively
    after trimming surrounding whitespace.
    """
    if value is None:
        return None
    try:
        if pd.isna(value):
            return None
    except (TypeError, ValueError):
        pass

    if isinstance(value, str):
        trimmed = value.strip()
        return trimmed if trimmed else None

    if isinstance(value, float):
        if value.is_integer():
            return str(int(value))
        return str(value).strip()

    text = str(value).strip()
    return text if text else None


def normalize_cell_value(value: Any) -> Any:
    """Normalize a non-identifier cell value, treating numeric zero as nonblank.

    Returns None for missing, NaN, empty, or whitespace-only string values.
    """
    if value is None:
        return None
    try:
        if pd.isna(value):
            return None
    except (TypeError, ValueError):
        pass

    if isinstance(value, str):
        trimmed = value.strip()
        return trimmed if trimmed else None

    return value


def inspect_worksheet_headers(file_path: Path, sheet_name: str) -> tuple[str, list[str]]:
    """Validate workbook/worksheet presence and ensure one identifier column exists.

    Returns:
        A tuple of (identifier_column_name, ordered_trimmed_headers).

    Raises:
        ConsolidationError: If the file cannot be read, the worksheet is missing,
            the header row is empty, or zero / multiple identifier aliases exist.
    """
    if not file_path.is_file():
        raise ConsolidationError(f"Missing required input file: '{file_path}'.")

    try:
        workbook = load_workbook(filename=file_path, read_only=True, data_only=True)
    except Exception as exc:
        raise ConsolidationError(
            f"Unable to open Excel workbook '{file_path}': {exc}"
        ) from exc

    try:
        if sheet_name not in workbook.sheetnames:
            available = ", ".join(workbook.sheetnames) or "<none>"
            raise ConsolidationError(
                f"Missing worksheet '{sheet_name}' in '{file_path.name}'. "
                f"Available worksheets: {available}."
            )

        worksheet = workbook[sheet_name]
        raw_header_row = next(
            worksheet.iter_rows(min_row=1, max_row=1, values_only=True),
            None,
        )
    finally:
        workbook.close()

    if raw_header_row is None:
        raise ConsolidationError(
            f"Worksheet '{sheet_name}' in '{file_path.name}' is empty and has no headers."
        )

    trimmed_headers = [
        str(cell).strip() if cell is not None else ""
        for cell in raw_header_row
    ]
    while trimmed_headers and trimmed_headers[-1] == "":
        trimmed_headers.pop()

    if not trimmed_headers or all(header == "" for header in trimmed_headers):
        raise ConsolidationError(
            f"Worksheet '{sheet_name}' in '{file_path.name}' has an empty header row."
        )

    matched_identifiers = [
        header for header in trimmed_headers if header in IDENTIFIER_ALIASES
    ]
    if len(matched_identifiers) == 0:
        expected = ", ".join(sorted(IDENTIFIER_ALIASES))
        raise ConsolidationError(
            f"Missing recognized identifier column in worksheet '{sheet_name}' "
            f"of '{file_path.name}'. Expected one of: {expected}."
        )
    if len(matched_identifiers) > 1:
        found = ", ".join(matched_identifiers)
        raise ConsolidationError(
            f"Multiple recognized identifier columns found in worksheet '{sheet_name}' "
            f"of '{file_path.name}': {found}. Exactly one is required."
        )

    return matched_identifiers[0], trimmed_headers


def load_source_data(
    input_dir: Path,
    source: SourceSpec,
) -> tuple[dict[str, dict[str, Any]], list[str], SourceStats]:
    """Read and normalize one Excel source worksheet.

    Repeated identifiers within the same worksheet are merged in row order by
    keeping the first nonblank value for each field.
    """
    file_path = input_dir / source.filename
    id_column, trimmed_headers = inspect_worksheet_headers(file_path, source.sheet_name)

    try:
        df = pd.read_excel(
            file_path,
            sheet_name=source.sheet_name,
            engine="openpyxl",
            dtype=object,
            keep_default_na=False,
        )
    except Exception as exc:
        raise ConsolidationError(
            f"Failed to read worksheet '{source.sheet_name}' in '{file_path}': {exc}"
        ) from exc

    # Align DataFrame columns with the validated, whitespace-trimmed headers.
    header_count = min(len(trimmed_headers), df.shape[1])
    df = df.iloc[:, :header_count].copy()
    df.columns = trimmed_headers[:header_count]
    for missing_col in trimmed_headers[header_count:]:
        if missing_col:
            df[missing_col] = None

    # Drop completely unnamed spacer columns if any existed before trailing trim.
    named_columns = [col for col in df.columns if col != ""]
    df = df[named_columns]

    attribute_columns = [col for col in named_columns if col != id_column]
    records_by_part: dict[str, dict[str, Any]] = {}
    valid_rows = 0
    skipped_rows = 0

    for row in df.to_dict(orient="records"):
        part_number = normalize_identifier(row.get(id_column))
        if part_number is None:
            skipped_rows += 1
            continue

        valid_rows += 1
        part_fields = records_by_part.setdefault(part_number, {})
        for col in attribute_columns:
            if col in part_fields:
                continue
            cleaned = normalize_cell_value(row.get(col))
            if cleaned is not None:
                part_fields[col] = cleaned

    stats = SourceStats(
        sheet_name=source.sheet_name,
        valid_rows=valid_rows,
        skipped_rows=skipped_rows,
    )
    return records_by_part, attribute_columns, stats


def build_summary_dataframe(
    source_stats: list[SourceStats],
    total_skipped_rows: int,
    total_unique_parts: int,
    multi_source_parts: int,
) -> pd.DataFrame:
    """Create the Summary DataFrame from per-source and overall metrics."""
    rows: list[dict[str, Any]] = []
    for stat in source_stats:
        rows.append(
            {
                "Metric": f"{stat.sheet_name} - Valid Rows",
                "Value": stat.valid_rows,
            }
        )
        rows.append(
            {
                "Metric": f"{stat.sheet_name} - Skipped Rows",
                "Value": stat.skipped_rows,
            }
        )

    rows.extend(
        [
            {"Metric": "Total Skipped Rows", "Value": total_skipped_rows},
            {"Metric": "Total Unique Parts", "Value": total_unique_parts},
            {
                "Metric": "Parts Appearing in Multiple Sources",
                "Value": multi_source_parts,
            },
        ]
    )
    return pd.DataFrame(rows, columns=["Metric", "Value"])


def consolidate_sources(
    input_dir: Path,
    sources: Sequence[SourceSpec] = DEFAULT_SOURCES,
) -> ConsolidationResult:
    """Consolidate part records across all configured Excel sources."""
    if not input_dir.exists() or not input_dir.is_dir():
        raise ConsolidationError(f"Input directory not found: '{input_dir}'.")

    if not sources:
        raise ConsolidationError("No input sources configured for consolidation.")

    per_source_records: dict[str, dict[str, dict[str, Any]]] = {}
    all_attribute_columns: list[str] = []
    seen_columns: set[str] = set()
    source_stats: list[SourceStats] = []
    all_part_numbers: set[str] = set()

    for source in sources:
        records, attr_cols, stats = load_source_data(input_dir, source)
        per_source_records[source.sheet_name] = records
        source_stats.append(stats)
        all_part_numbers.update(records.keys())

        for col in attr_cols:
            if col not in seen_columns:
                seen_columns.add(col)
                all_attribute_columns.append(col)

    priority_ordered_sources = sorted(sources, key=lambda src: src.priority)
    sorted_parts = sorted(all_part_numbers)

    consolidated_rows: list[dict[str, Any]] = []
    multi_source_parts = 0

    for part_number in sorted_parts:
        row_data: dict[str, Any] = {CANONICAL_ID_COLUMN: part_number}
        contributing_sources: list[str] = []

        for source in priority_ordered_sources:
            source_records = per_source_records[source.sheet_name]
            if part_number not in source_records:
                continue

            contributing_sources.append(source.sheet_name)
            for col, value in source_records[part_number].items():
                if col not in row_data:
                    row_data[col] = value

        for col in all_attribute_columns:
            row_data.setdefault(col, None)

        if len(contributing_sources) > 1:
            multi_source_parts += 1

        row_data[SOURCES_COLUMN] = ", ".join(contributing_sources)
        consolidated_rows.append(row_data)

    output_columns = [CANONICAL_ID_COLUMN, *all_attribute_columns, SOURCES_COLUMN]
    consolidated_df = pd.DataFrame(consolidated_rows, columns=output_columns)

    total_skipped_rows = sum(stat.skipped_rows for stat in source_stats)
    total_unique_parts = len(sorted_parts)
    summary_df = build_summary_dataframe(
        source_stats=source_stats,
        total_skipped_rows=total_skipped_rows,
        total_unique_parts=total_unique_parts,
        multi_source_parts=multi_source_parts,
    )

    return ConsolidationResult(
        consolidated_df=consolidated_df,
        summary_df=summary_df,
        source_stats=source_stats,
        total_skipped_rows=total_skipped_rows,
        total_unique_parts=total_unique_parts,
        multi_source_parts=multi_source_parts,
    )


def format_worksheet(
    worksheet: Worksheet,
    text_columns: set[str] | None = None,
) -> None:
    """Apply clean formatting, text cell format, and auto-fitted column widths."""
    header_fill = PatternFill(start_color="D9E1F2", end_color="D9E1F2", fill_type="solid")
    header_font = Font(bold=True)
    header_alignment = Alignment(horizontal="left", vertical="center")

    worksheet.freeze_panes = "A2"

    text_col_indices: set[int] = set()
    for col_idx, cell in enumerate(worksheet[1], start=1):
        cell.fill = header_fill
        cell.font = header_font
        cell.alignment = header_alignment
        if text_columns and cell.value in text_columns:
            text_col_indices.add(col_idx)

    for row in worksheet.iter_rows(min_row=2):
        for col_idx, cell in enumerate(row, start=1):
            if col_idx in text_col_indices and cell.value is not None:
                cell.number_format = "@"

    for col_idx in range(1, worksheet.max_column + 1):
        column_letter = get_column_letter(col_idx)
        max_len = 0
        for row_idx in range(1, worksheet.max_row + 1):
            value = worksheet.cell(row=row_idx, column=col_idx).value
            if value is not None:
                max_len = max(max_len, len(str(value)))
        worksheet.column_dimensions[column_letter].width = max(max_len + 4, 12)


def write_excel_report(result: ConsolidationResult, output_path: Path) -> Path:
    """Write Consolidated and Summary worksheets to the target Excel file."""
    output_path.parent.mkdir(parents=True, exist_ok=True)

    with pd.ExcelWriter(output_path, engine="openpyxl") as writer:
        result.consolidated_df.to_excel(
            writer,
            sheet_name="Consolidated",
            index=False,
        )
        result.summary_df.to_excel(
            writer,
            sheet_name="Summary",
            index=False,
        )

        format_worksheet(
            writer.sheets["Consolidated"],
            text_columns={CANONICAL_ID_COLUMN},
        )
        format_worksheet(writer.sheets["Summary"])

    return output_path


def parse_args(argv: Sequence[str] | None = None) -> argparse.Namespace:
    """Parse command-line arguments for the Excel consolidation CLI."""
    parser = argparse.ArgumentParser(
        description="Consolidate part master, image, supplier, and schedule Excel files."
    )
    parser.add_argument(
        "--input-dir",
        type=Path,
        default=Path("inputs"),
        help="Directory containing input Excel workbooks (default: inputs).",
    )
    parser.add_argument(
        "--output",
        type=Path,
        default=Path("output/consolidated.xlsx"),
        help="Output Excel report path (default: output/consolidated.xlsx).",
    )
    return parser.parse_args(argv)


def main(argv: Sequence[str] | None = None) -> int:
    """CLI entry point."""
    args = parse_args(argv)
    try:
        result = consolidate_sources(args.input_dir)
        output_file = write_excel_report(result, args.output)
    except ConsolidationError as exc:
        print(f"Error: {exc}", file=sys.stderr)
        return 1
    except Exception as exc:  # pragma: no cover - defensive fallback
        print(f"Unexpected error during consolidation: {exc}", file=sys.stderr)
        return 1

    print(
        f"Consolidation complete: {result.total_unique_parts} unique parts written to "
        f"'{output_file}' (skipped rows: {result.total_skipped_rows})."
    )
    return 0


if __name__ == "__main__":
    raise SystemExit(main())
