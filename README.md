# Excel Data Consolidation System

**An automated Python solution for consolidating multiple Excel workbooks into a unified, validated report with intelligent duplicate handling and priority-based data resolution.**

---

## Overview

The Excel Data Consolidation System is a command-line application that automates the process of combining part-related information from multiple Excel workbooks.

It integrates data from four independent sources, standardizes inconsistent identifiers, handles missing and duplicate records, and resolves conflicting values using a predefined source-priority mechanism.

The application generates a structured Excel report containing consolidated records and summary statistics.

## Key Features

- **Multi-source Integration:** Combines data from four Excel workbooks.
- **Identifier Standardization:** Recognizes multiple part-number column naming conventions.
- **Data Validation:** Validates input files, worksheet names, and column structures.
- **Data Cleaning:** Removes unnecessary whitespace and handles missing values.
- **Duplicate Management:** Prevents duplicate output records and retains the first nonblank value.
- **Priority-based Resolution:** Resolves conflicting values using configurable source precedence.
- **Data Integrity:** Preserves text identifiers, leading zeros stored as text, and numeric zero values.
- **Automated Reporting:** Generates consolidated and summary worksheets.
- **Error Handling:** Provides meaningful validation and execution errors.
- **Automated Testing:** Uses Pytest to verify core functionality.

---

## System Architecture

```mermaid
flowchart TD
    subgraph INPUT["INPUT LAYER"]
        A["Parts Master.xlsx"]
        B["Image Tracker.xlsx"]
        C["Supplier Details.xlsx"]
        D["Schedule Tracker.xlsx"]
    end

    subgraph PROCESS["PROCESSING LAYER"]
        E["Input Validation"]
        F["Data Extraction"]
        G["Identifier Normalization"]
        H["Data Cleaning"]
        I["Duplicate Handling"]
        J["Priority-based Consolidation"]
        K["Summary Statistics"]
    end

    subgraph OUTPUT["OUTPUT LAYER"]
        L["Consolidated Worksheet"]
        M["Summary Worksheet"]
        N["consolidated.xlsx"]
    end

    A --> E
    B --> E
    C --> E
    D --> E

    E --> F --> G --> H --> I --> J --> K

    K --> L
    K --> M
    L --> N
    M --> N

    style INPUT fill:#e8f1ff,stroke:#3973ac,color:#172b4d
    style PROCESS fill:#fff4dc,stroke:#c28b25,color:#493500
    style OUTPUT fill:#e5f5e9,stroke:#39844a,color:#153c20
```

### Processing Workflow

1. **Input Validation:** Checks required workbooks, worksheets, and identifier columns.
2. **Data Extraction:** Reads Excel worksheets into Pandas DataFrames.
3. **Normalization:** Standardizes part-number identifiers and column values.
4. **Duplicate Handling:** Groups records by part number and retains the first nonblank value per field within each source.
5. **Data Consolidation:** Merges records using source priority.
6. **Summary Generation:** Calculates row counts, skipped records, unique parts, and multi-source records.
7. **Excel Export:** Generates a formatted workbook with two worksheets.

---

## Source Priority Rules

When multiple workbooks contain different values for the same part, the application follows this precedence:

| Priority | Source |
|:---:|---|
| 1 | Parts Master |
| 2 | Schedule Tracker |
| 3 | Image Tracker |
| 4 | Supplier Details |

**Resolution strategy:** The first available nonblank value from the highest-priority source is selected. Lower-priority sources only fill fields that remain unavailable.

For example:

| Source | Material |
|---|---|
| Parts Master | PP |
| Schedule Tracker | PP-TD20 |
| Image Tracker | Blank |
| Supplier Details | ABS |

**Final Material: PP**

This ensures consistent conflict resolution while retaining information from lower-priority sources when higher-priority values are missing.

---

## Technology Stack

| Technology | Responsibility |
|---|---|
| Python | Application logic and processing |
| Pandas | Data extraction, cleaning, and consolidation |
| OpenPyXL | Excel workbook operations and formatting |
| Argparse | Command-line interface |
| Pytest | Automated testing |

---

## Project Structure

```text
GT-Solve-Consolidation/
│
├── inputs/
│   ├── parts_master.xlsx
│   ├── image_tracker.xlsx
│   ├── supplier_details.xlsx
│   └── schedule_tracker.xlsx
│
├── output/
│   └── consolidated.xlsx
│
├── tests/
│   └── test_consolidation.py
│
├── consolidate.py
├── requirements.txt
├── README.md
└── .gitignore
```

### Main Components

| Component | Description |
|---|---|
| `inputs/` | Contains the four source Excel workbooks |
| `consolidate.py` | Implements validation, cleaning, consolidation, CLI, and export |
| `tests/` | Contains automated test cases |
| `output/` | Stores the generated Excel report |
| `requirements.txt` | Lists project dependencies |
| `README.md` | Project documentation |

---

## Installation & Setup

### Prerequisites

- Python 3.10+
- Git

### 1. Clone the Repository

```bash
git clone https://github.com/Aadhish123/GT-Solve-Consolidation.git
```

### 2. Navigate to the Project

```bash
cd GT-Solve-Consolidation
```

### 3. Create a Virtual Environment

```bash
python -m venv .venv
```

Activate on Windows PowerShell:

```powershell
.\.venv\Scripts\Activate.ps1
```

Activate on macOS/Linux:

```bash
source .venv/bin/activate
```

### 4. Install Dependencies

```bash
pip install -r requirements.txt
```

---

## Execution

Run the application from the project root:

```bash
python consolidate.py --input-dir inputs --output output/consolidated.xlsx
```

### Command-Line Arguments

| Argument | Description | Default |
|---|---|---|
| `--input-dir` | Input Excel directory | `inputs` |
| `--output` | Generated report path | `output/consolidated.xlsx` |

The application validates the input files, performs consolidation, and exports the final Excel workbook.

---

## Output Report

The generated file is:

`output/consolidated.xlsx`

It contains two worksheets:

### 1. Consolidated

Contains:
- Unique Part Number
- Description
- Material
- Image Status
- Supplier
- Schedule Status
- Sources

The `Sources` column identifies the contributing worksheets in priority order.

### 2. Summary

Contains:
- Valid rows per source
- Skipped rows per source
- Total skipped rows
- Total unique parts
- Number of parts appearing in multiple sources

### Expected Sample Results

| Metric | Expected Result |
|---|---:|
| Valid rows per source | 3 each |
| Total skipped rows | 1 |
| Total unique parts | 5 |
| Parts in multiple sources | 4 |
| Output worksheets | 2 |

---

## Testing

The project uses Pytest for automated testing.

Run all tests:

```bash
python -m pytest -v
```

### Test Scenarios

- Identifier column alias recognition.
- Source-priority conflict resolution.
- Fallback for blank higher-priority values.
- Duplicate identifier handling.
- Missing identifier filtering.
- Leading-zero preservation.
- Numeric zero handling.
- Case-sensitive identifier matching.
- Header and text normalization.
- Dynamic source column handling.
- Input validation and error handling.
- End-to-end output verification.
- Command-line execution.

---

## Design Considerations

- **Reliability:** Validates input structure before processing.
- **Consistency:** Applies a deterministic source-priority strategy.
- **Data Integrity:** Retains valid values and prevents accidental overwrites.
- **Maintainability:** Uses modular functions and structured data classes.
- **Reusability:** Accepts input and output paths through command-line arguments.
- **Traceability:** Records contributing sources for each consolidated part.

---

## Future Enhancements

- Configurable source definitions and priority rules.
- Support for additional spreadsheet formats.
- Detailed execution logging.
- Performance improvements for large datasets.
- Graphical user interface for non-technical users.

---

## Author

**Aadhish**

GitHub: [Aadhish123](https://github.com/Aadhish123)

**Project:** GT Solve – Python Assignment

---

*Developed as a Python-based data processing and Excel automation solution.*
