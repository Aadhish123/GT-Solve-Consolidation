"""Automated tests for the Excel Data Consolidation System."""

from __future__ import annotations

from pathlib import Path
import sys

from openpyxl import Workbook, load_workbook
import pandas as pd
import pytest

PROJECT_ROOT = Path(__file__).resolve().parent.parent
if str(PROJECT_ROOT) not in sys.path:
    sys.path.insert(0, str(PROJECT_ROOT))

from consolidate import (  # noqa: E402
    ConsolidationError,
    consolidate_sources,
    main,
    write_excel_report,
)


def create_workbook(
    path: Path,
    sheet_name: str,
    headers: list[str],
    rows: list[list[object]],
) -> None:
    """Write a single-sheet Excel workbook for test fixtures."""
    wb = Workbook()
    ws = wb.active
    ws.title = sheet_name
    ws.append(headers)
    for row in rows:
        ws.append(row)
    wb.save(path)


def build_four_workbooks(
    directory: Path,
    parts_master_rows: list[list[object]] | None = None,
    image_tracker_rows: list[list[object]] | None = None,
    supplier_details_rows: list[list[object]] | None = None,
    schedule_tracker_rows: list[list[object]] | None = None,
    parts_master_headers: list[str] | None = None,
    image_tracker_headers: list[str] | None = None,
    supplier_details_headers: list[str] | None = None,
    schedule_tracker_headers: list[str] | None = None,
) -> Path:
    """Create the standard four input workbooks in a temporary directory."""
    directory.mkdir(parents=True, exist_ok=True)

    create_workbook(
        directory / "parts_master.xlsx",
        "Parts Master",
        parts_master_headers or ["Part Number", "Description", "Material"],
        parts_master_rows if parts_master_rows is not None else [],
    )
    create_workbook(
        directory / "image_tracker.xlsx",
        "Image Tracker",
        image_tracker_headers or ["Part No", "Description", "Image Status"],
        image_tracker_rows if image_tracker_rows is not None else [],
    )
    create_workbook(
        directory / "supplier_details.xlsx",
        "Supplier Details",
        supplier_details_headers or ["Part_Number", "Supplier", "Material"],
        supplier_details_rows if supplier_details_rows is not None else [],
    )
    create_workbook(
        directory / "schedule_tracker.xlsx",
        "Schedule Tracker",
        schedule_tracker_headers or ["PartNumber", "Material", "Schedule Status"],
        schedule_tracker_rows if schedule_tracker_rows is not None else [],
    )
    return directory


def test_identifier_column_aliases_recognized(tmp_path: Path) -> None:
    """All four identifier column aliases (even with whitespace) are recognized."""
    input_dir = build_four_workbooks(
        tmp_path,
        parts_master_headers=[" Part Number ", "Description"],
        parts_master_rows=[["P100", "From Part Number"]],
        image_tracker_headers=["Part No", "Image Status"],
        image_tracker_rows=[["P101", "Available"]],
        supplier_details_headers=["Part_Number", "Supplier"],
        supplier_details_rows=[["P102", "Vendor X"]],
        schedule_tracker_headers=[" PartNumber ", "Schedule Status"],
        schedule_tracker_rows=[["P103", "On Track"]],
    )

    result = consolidate_sources(input_dir)
    df = result.consolidated_df

    assert df["Part Number"].tolist() == ["P100", "P101", "P102", "P103"]
    assert df.loc[df["Part Number"] == "P100", "Description"].iloc[0] == "From Part Number"
    assert df.loc[df["Part Number"] == "P101", "Image Status"].iloc[0] == "Available"
    assert df.loc[df["Part Number"] == "P102", "Supplier"].iloc[0] == "Vendor X"
    assert df.loc[df["Part Number"] == "P103", "Schedule Status"].iloc[0] == "On Track"


def test_conflicting_values_follow_source_priority(tmp_path: Path) -> None:
    """Priority order: Parts Master > Schedule Tracker > Image Tracker > Supplier Details."""
    input_dir = build_four_workbooks(
        tmp_path,
        parts_master_headers=["Part Number", "FieldA"],
        parts_master_rows=[["P1", "From Master"]],
        schedule_tracker_headers=["PartNumber", "FieldA", "FieldB"],
        schedule_tracker_rows=[["P1", "From Schedule", "Schedule B"]],
        image_tracker_headers=["Part No", "FieldA", "FieldB", "FieldC"],
        image_tracker_rows=[["P1", "From Image", "Image B", "Image C"]],
        supplier_details_headers=["Part_Number", "FieldA", "FieldB", "FieldC", "FieldD"],
        supplier_details_rows=[["P1", "From Supplier", "Supplier B", "Supplier C", "Supplier D"]],
    )

    result = consolidate_sources(input_dir)
    row = result.consolidated_df.iloc[0]

    assert row["FieldA"] == "From Master"
    assert row["FieldB"] == "Schedule B"
    assert row["FieldC"] == "Image C"
    assert row["FieldD"] == "Supplier D"
    assert row["Sources"] == "Parts Master, Schedule Tracker, Image Tracker, Supplier Details"


def test_blank_higher_priority_filled_from_lower_priority(tmp_path: Path) -> None:
    """Blank or whitespace-only values in higher-priority sources fall back cleanly."""
    input_dir = build_four_workbooks(
        tmp_path,
        parts_master_rows=[["P010", "   ", None]],
        schedule_tracker_rows=[["P010", "", "Delayed"]],
        image_tracker_rows=[["P010", "Image Desc", "Available"]],
        supplier_details_rows=[["P010", "Supplier Z", "Steel"]],
    )

    result = consolidate_sources(input_dir)
    row = result.consolidated_df.iloc[0]

    assert row["Description"] == "Image Desc"
    assert row["Material"] == "Steel"
    assert row["Image Status"] == "Available"
    assert row["Schedule Status"] == "Delayed"
    assert row["Supplier"] == "Supplier Z"


def test_duplicate_identifiers_do_not_create_duplicate_rows(tmp_path: Path) -> None:
    """Repeated IDs merge in row order using first nonblank value and emit one row."""
    input_dir = build_four_workbooks(
        tmp_path,
        parts_master_rows=[
            ["P001", None, "PP"],
            ["P001", "First Nonblank Desc", "ABS"],
            ["P001", "Later Desc", "Steel"],
        ],
        image_tracker_rows=[
            ["P001", "Image Desc", None],
            ["P001", "Image Desc 2", "Available"],
        ],
        supplier_details_rows=[],
        schedule_tracker_rows=[],
    )

    result = consolidate_sources(input_dir)
    df = result.consolidated_df

    assert len(df) == 1
    row = df.iloc[0]
    assert row["Part Number"] == "P001"
    assert row["Description"] == "First Nonblank Desc"
    assert row["Material"] == "PP"
    assert row["Image Status"] == "Available"
    assert row["Sources"] == "Parts Master, Image Tracker"


def test_missing_and_whitespace_identifiers_are_skipped(tmp_path: Path) -> None:
    """Missing and whitespace-only identifiers are skipped and counted per source."""
    input_dir = build_four_workbooks(
        tmp_path,
        parts_master_rows=[
            [None, "Missing ID", "PP"],
            ["   ", "Whitespace ID", "ABS"],
            ["P001", "Valid Part", "Steel"],
        ],
        image_tracker_rows=[["", "Empty ID", "Missing"]],
        supplier_details_rows=[["P002", "Supplier A", "PP"]],
        schedule_tracker_rows=[["\t ", "PP", "Delayed"]],
    )

    result = consolidate_sources(input_dir)
    stats_by_sheet = {s.sheet_name: s for s in result.source_stats}

    assert stats_by_sheet["Parts Master"].valid_rows == 1
    assert stats_by_sheet["Parts Master"].skipped_rows == 2
    assert stats_by_sheet["Image Tracker"].valid_rows == 0
    assert stats_by_sheet["Image Tracker"].skipped_rows == 1
    assert stats_by_sheet["Supplier Details"].valid_rows == 1
    assert stats_by_sheet["Supplier Details"].skipped_rows == 0
    assert stats_by_sheet["Schedule Tracker"].valid_rows == 0
    assert stats_by_sheet["Schedule Tracker"].skipped_rows == 1
    assert result.total_skipped_rows == 4
    assert result.consolidated_df["Part Number"].tolist() == ["P001", "P002"]


def test_sample_dataset_produces_expected_records_and_summary(tmp_path: Path) -> None:
    """Sample dataset in inputs/ produces the exact 5 records and expected summary."""
    sample_inputs_dir = PROJECT_ROOT / "inputs"
    output_file = tmp_path / "consolidated.xlsx"

    result = consolidate_sources(sample_inputs_dir)
    write_excel_report(result, output_file)

    df = result.consolidated_df
    assert list(df.columns) == [
        "Part Number",
        "Description",
        "Material",
        "Image Status",
        "Supplier",
        "Schedule Status",
        "Sources",
    ]
    assert len(df) == 5
    assert df["Part Number"].tolist() == ["P001", "P002", "P003", "P004", "P005"]

    records = df.set_index("Part Number").to_dict(orient="index")

    assert records["P001"]["Description"] == "Front Bumper"
    assert records["P001"]["Material"] == "PP"
    assert records["P001"]["Image Status"] == "Available"
    assert records["P001"]["Supplier"] == "Supplier A"
    assert records["P001"]["Schedule Status"] == "On Track"
    assert records["P001"]["Sources"] == (
        "Parts Master, Schedule Tracker, Image Tracker, Supplier Details"
    )

    assert records["P002"]["Description"] == "Mounting Bracket"
    assert records["P002"]["Material"] == "Steel"
    assert pd.isna(records["P002"]["Image Status"])
    assert records["P002"]["Supplier"] == "Supplier B"
    assert pd.isna(records["P002"]["Schedule Status"])
    assert records["P002"]["Sources"] == "Parts Master, Supplier Details"

    assert records["P003"]["Description"] == "Side Cover"
    assert records["P003"]["Material"] == "ABS"
    assert records["P003"]["Image Status"] == "Missing"
    assert pd.isna(records["P003"]["Supplier"])
    assert records["P003"]["Schedule Status"] == "Delayed"
    assert records["P003"]["Sources"] == "Parts Master, Schedule Tracker, Image Tracker"

    assert records["P004"]["Description"] == "Rear Cover"
    assert records["P004"]["Material"] == "PP"
    assert records["P004"]["Image Status"] == "Available"
    assert pd.isna(records["P004"]["Supplier"])
    assert records["P004"]["Schedule Status"] == "On Track"
    assert records["P004"]["Sources"] == "Schedule Tracker, Image Tracker"

    assert pd.isna(records["P005"]["Description"])
    assert records["P005"]["Material"] == "Aluminium"
    assert pd.isna(records["P005"]["Image Status"])
    assert records["P005"]["Supplier"] == "Supplier C"
    assert pd.isna(records["P005"]["Schedule Status"])
    assert records["P005"]["Sources"] == "Supplier Details"

    summary_map = dict(zip(result.summary_df["Metric"], result.summary_df["Value"]))
    assert summary_map["Parts Master - Valid Rows"] == 3
    assert summary_map["Parts Master - Skipped Rows"] == 1
    assert summary_map["Image Tracker - Valid Rows"] == 3
    assert summary_map["Image Tracker - Skipped Rows"] == 0
    assert summary_map["Supplier Details - Valid Rows"] == 3
    assert summary_map["Supplier Details - Skipped Rows"] == 0
    assert summary_map["Schedule Tracker - Valid Rows"] == 3
    assert summary_map["Schedule Tracker - Skipped Rows"] == 0
    assert summary_map["Total Skipped Rows"] == 1
    assert summary_map["Total Unique Parts"] == 5
    assert summary_map["Parts Appearing in Multiple Sources"] == 4

    wb = load_workbook(output_file)
    assert wb.sheetnames == ["Consolidated", "Summary"]
    assert wb["Consolidated"].max_row == 6  # 1 header + 5 records
    assert wb["Summary"].max_row == 12  # 1 header + 11 metrics
    wb.close()


def test_leading_zeros_preserved_as_strings(tmp_path: Path) -> None:
    """Leading zeros in text part numbers are preserved across read and Excel export."""
    input_dir = build_four_workbooks(
        tmp_path,
        parts_master_rows=[["00123", "Spacer", "Steel"]],
        image_tracker_rows=[["00123", "Spacer Img", "Available"]],
    )

    result = consolidate_sources(input_dir)
    assert result.consolidated_df["Part Number"].tolist() == ["00123"]

    out_path = tmp_path / "out.xlsx"
    write_excel_report(result, out_path)

    wb = load_workbook(out_path)
    part_cell = wb["Consolidated"]["A2"]
    assert part_cell.value == "00123"
    assert isinstance(part_cell.value, str)
    assert part_cell.number_format == "@"
    wb.close()


def test_numeric_zero_not_treated_as_blank(tmp_path: Path) -> None:
    """Numeric zero in a higher-priority source is kept instead of falling back."""
    input_dir = build_four_workbooks(
        tmp_path,
        parts_master_headers=["Part Number", "Lead Time"],
        parts_master_rows=[["P001", 0]],
        schedule_tracker_headers=["PartNumber", "Lead Time"],
        schedule_tracker_rows=[["P001", 14]],
    )

    result = consolidate_sources(input_dir)
    assert result.consolidated_df.iloc[0]["Lead Time"] == 0

    out_path = tmp_path / "zero.xlsx"
    write_excel_report(result, out_path)
    wb = load_workbook(out_path)
    assert wb["Consolidated"]["B2"].value == 0
    wb.close()


def test_case_sensitive_and_trimmed_identifiers(tmp_path: Path) -> None:
    """Identifiers are trimmed before matching and matched case-sensitively."""
    input_dir = build_four_workbooks(
        tmp_path,
        parts_master_rows=[["  P001  ", "Upper Case", "PP"]],
        image_tracker_rows=[["p001", "Lower Case", "Available"]],
    )

    result = consolidate_sources(input_dir)
    assert result.consolidated_df["Part Number"].tolist() == ["P001", "p001"]
    assert result.total_unique_parts == 2
    assert result.multi_source_parts == 0


def test_extra_source_columns_union_preserved(tmp_path: Path) -> None:
    """Additional columns from any input sheet appear in the union output."""
    input_dir = build_four_workbooks(
        tmp_path,
        parts_master_headers=["Part Number", "Weight Kg"],
        parts_master_rows=[["P001", 2.5]],
        image_tracker_headers=["Part No", "Image Status"],
        supplier_details_headers=["Part_Number", "Country"],
        supplier_details_rows=[["P001", "India"]],
        schedule_tracker_headers=["PartNumber", "Schedule Status"],
    )

    result = consolidate_sources(input_dir)
    assert list(result.consolidated_df.columns) == [
        "Part Number",
        "Weight Kg",
        "Image Status",
        "Country",
        "Schedule Status",
        "Sources",
    ]
    assert result.consolidated_df.iloc[0]["Weight Kg"] == 2.5
    assert result.consolidated_df.iloc[0]["Country"] == "India"


def test_validation_errors(tmp_path: Path) -> None:
    """Missing files, worksheets, or invalid identifier counts raise clear errors."""
    # 1. Missing input file
    incomplete_dir = tmp_path / "missing_file"
    incomplete_dir.mkdir()
    with pytest.raises(ConsolidationError, match="Missing required input file"):
        consolidate_sources(incomplete_dir)

    # 2. Missing worksheet
    missing_sheet_dir = build_four_workbooks(tmp_path / "missing_sheet")
    create_workbook(
        missing_sheet_dir / "parts_master.xlsx",
        "Wrong Sheet",
        ["Part Number", "Description"],
        [],
    )
    with pytest.raises(ConsolidationError, match="Missing worksheet 'Parts Master'"):
        consolidate_sources(missing_sheet_dir)

    # 3. Missing identifier column
    missing_id_dir = build_four_workbooks(
        tmp_path / "missing_id",
        parts_master_headers=["SKU", "Description"],
    )
    with pytest.raises(ConsolidationError, match="Missing recognized identifier column"):
        consolidate_sources(missing_id_dir)

    # 4. Multiple identifier columns
    multi_id_dir = build_four_workbooks(
        tmp_path / "multi_id",
        parts_master_headers=["Part Number", "Part No", "Description"],
    )
    with pytest.raises(ConsolidationError, match="Multiple recognized identifier columns"):
        consolidate_sources(multi_id_dir)


def test_cli_execution(tmp_path: Path) -> None:
    """CLI exits with 0 on valid inputs and writes the output workbook."""
    output_path = tmp_path / "nested" / "consolidated.xlsx"
    exit_code = main(
        [
            "--input-dir",
            str(PROJECT_ROOT / "inputs"),
            "--output",
            str(output_path),
        ]
    )

    assert exit_code == 0
    assert output_path.is_file()

    bad_exit_code = main(["--input-dir", str(tmp_path / "does_not_exist")])
    assert bad_exit_code == 1
