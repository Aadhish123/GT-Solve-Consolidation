# Excel Data Consolidation System

A Python command-line application built with **Pandas**, **OpenPyXL**, **Argparse**, and **Pytest** to consolidate part data from four separate Excel workbooks into a single standardized Excel report (`output/consolidated.xlsx`).

## Project Structure

```text
GT-Solve-Excel-Consolidation/
│
├── inputs/
│   ├── parts_master.xlsx       # Worksheet: Parts Master
│   ├── image_tracker.xlsx      # Worksheet: Image Tracker
│   ├── supplier_details.xlsx   # Worksheet: Supplier Details
│   └── schedule_tracker.xlsx   # Worksheet: Schedule Tracker
├── output/
│   └── consolidated.xlsx       # Generated report (Consolidated & Summary sheets)
├── tests/
│   └── test_consolidation.py   # Automated pytest test suite
├── consolidate.py              # CLI, validation, consolidation, and Excel export logic
├── requirements.txt            # Python dependencies
├── README.md                   # Project documentation
└── .gitignore                  # Git ignore rules
```

## Installation

1. Ensure Python 3.10+ is installed.
2. Create and activate a virtual environment (recommended):

   ```bash
   python -m venv .venv
   # Windows
   .venv\Scripts\activate
   # macOS/Linux
   source .venv/bin/activate
   ```

3. Install dependencies:

   ```bash
   pip install -r requirements.txt
   ```

## Execution

Run the consolidation CLI from the project root:

```bash
python consolidate.py --input-dir inputs --output output/consolidated.xlsx
```

### CLI Options

- `--input-dir`: Directory containing the four input Excel workbooks (default: `inputs`).
- `--output`: Path where the consolidated Excel report will be written (default: `output/consolidated.xlsx`).

## Consolidation Logic

1. **Schema & Identifier Validation**:
   - Verifies that the input directory, all four expected `.xlsx` files, and their exact target worksheets exist.
   - Trims leading/trailing whitespace from all column headers and text cell values.
   - Recognizes `Part Number`, `Part No`, `Part_Number`, and `PartNumber` as equivalent identifier columns and enforces that **exactly one** recognized identifier column exists per worksheet.
   - Stops with a clear error message if any file, worksheet, or valid identifier column is missing, or if multiple identifier columns exist in a worksheet.

2. **Identifier Normalization & Row Filtering**:
   - Preserves part numbers as strings (including leading zeros stored as text) and matches identifiers case-sensitively after trimming whitespace.
   - Skips rows with missing or whitespace-only identifiers and records skipped counts per source.

3. **Intra-Source Deduplication**:
   - Processes rows in worksheet order for repeated identifiers within the same sheet, selecting the first nonblank value per field.
   - Numeric zero (`0` / `0.0`) is treated as a valid nonblank value.

4. **Cross-Source Priority Resolution**:
   - Merges the union of all unique part numbers and all source columns across the four worksheets.
   - Resolves each field by taking the first nonblank value according to the priority order:
     `Parts Master > Schedule Tracker > Image Tracker > Supplier Details`
   - Adds a `Sources` column listing each contributing worksheet once, ordered by priority.
   - Sorts output records by `Part Number` ascending.

5. **Output Workbook (`output/consolidated.xlsx`)**:
   - **Consolidated**: Merged part records with `Part Number` formatted as text (`@`), styled headers, frozen header row, and auto-fitted column widths.
   - **Summary**: Valid and skipped rows per source, total skipped rows, total unique parts, and count of parts appearing in multiple sources.

## Assumptions

- Each input workbook is stored in `--input-dir` with the expected filename and worksheet name (`Parts Master`, `Image Tracker`, `Supplier Details`, `Schedule Tracker`).
- Column headers are located on row 1 of each worksheet.
- Blank cells, `NaN`, and whitespace-only strings are considered blank; numeric `0` and literal strings such as `"NA"` are preserved as nonblank values.
- Leading zeros in part numbers are stored as text in Excel so they are preserved on read and written back as text (`@` number format).
- Parts are sorted lexicographically by `Part Number` string value.

## Testing

Run the automated test suite with `pytest`:

```bash
python -m pytest -v
```

The tests in `tests/test_consolidation.py` cover:
- Recognition of all identifier column aliases (`Part Number`, `Part No`, `Part_Number`, `PartNumber`)
- Priority-based conflict resolution across all four sources
- Blank-value fallback from lower-priority sources
- Deduplication of repeated identifiers within a worksheet
- Skipping and counting of missing / whitespace-only identifiers
- End-to-end verification of the sample dataset (`5` consolidated rows and exact summary totals)
- Preservation of leading zeros as strings and numeric `0` as nonblank
- Case-sensitive identifier matching, header/value trimming, dynamic union of extra columns, validation errors, and CLI execution
