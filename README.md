# Data Cleaning CLI

A Python command-line tool for cleaning, validating, transforming, merging, and analyzing CSV/XLSX datasets — with explicit user control over potentially destructive operations.

Built with **Python, pandas, openpyxl, and Rich**.

![Data Cleaning CLI Help](assets/cli-help.png)

---

## Overview

Cleaning real-world spreadsheet data often involves repetitive operations, inconsistent formatting, missing values, duplicates, invalid entries, and structural problems.

**Data Cleaning CLI** provides an interactive workflow for diagnosing and cleaning CSV and Excel files while giving the user control over important decisions.

The tool is designed around one principle:

> **Never silently make a potentially destructive decision on the user's behalf.**

For example, instead of automatically replacing missing values with `0`, `NA`, or `NULL`, the CLI asks the user what should happen.

---

## Features

### 🧹 Data Cleaning

- Remove empty rows
- Remove empty columns
- Remove exact duplicate rows *(opt-in)*
- Standardize column names
- Strip leading/trailing whitespace
- Normalize typography
  - Smart quotes
  - Dashes
  - Other common typographical inconsistencies
- Normalize missing-value tokens
  - `N/A`
  - `NA`
  - `null`
  - `None`
  - etc.
- Standardize date formats
  - DMY
  - MDY
  - YMD
- Selective-column cleaning
- Dry-run / preview mode

---

### 🔍 Data Validation & Diagnostics

Validation is diagnostic by design.

The tool reports potential problems without automatically modifying the affected data.

Supported diagnostics include:

- Invalid email detection
- Invalid phone number detection
- Missing-value analysis
- Numeric type-mismatch detection
- Statistical outlier detection using IQR
- Fuzzy near-duplicate detection
- Referential-integrity diagnostics

---

### 📊 Data Analysis

The CLI can perform:

- Descriptive statistics
- Groupby aggregation
- Correlation matrices
- Missing-value analysis
- Basic dataset profiling

---

### 🔄 Data Operations

- Find & replace
- Split columns
- Combine columns
- CSV → XLSX conversion
- XLSX → CSV conversion
- Merge multiple files
- Deduplicate during multi-file merges
- Join two datasets
- Referential-integrity reporting
- Fuzzy category consolidation
  - Propose possible consolidations
  - Review proposed changes
  - Apply changes explicitly

---

## Excel / XLSX Handling

The tool uses `openpyxl` for Excel processing and is designed to preserve important workbook properties during cleaning.

Where supported, the workflow preserves:

- Fonts
- Fills
- Borders
- Number formats
- Column widths
- Freeze panes
- Filters
- Tables
- Formulas
- Workbook structure

This is particularly important when working with business spreadsheets where formatting and formulas are part of the usable dataset.

---

## Performance

The tool was tested against a deliberately messy Excel workbook containing:

**4,000 rows × 160 columns**

Approximately:

**640,000 cells**

Processing time:

**~19.5 seconds**

The test included data-cleaning operations and validation against deliberately problematic data.

---

## Example Run

The following screenshots show a complete cleaning workflow.

**1. Configure and start the cleaning job**

![Cleaning workflow](assets/cli-interact.png)

**2. Processing completed**

![Final results](assets/demo-result.png)

---

## Reports

After processing, the tool can generate a Markdown report containing information such as:

- Problems detected
- Validation findings
- Changes performed
- Operations applied
- Processing time

This provides an auditable summary of what happened to the dataset instead of leaving the user with only a modified file.

---

## Design Principles

### Explicit decisions

The tool does not assume that every dataset should be cleaned in the same way.

For potentially destructive operations, the user is asked for explicit instructions.

Examples:

```text
Should missing values be:
1. Left blank
2. Replaced with NA
3. Replaced with NULL
4. Replaced with 0


## 🛠️ Tech Stack

| Technology      | Purpose                                     |
| --------------- | ------------------------------------------- |
| **Python**      | Core application                            |
| **pandas**      | Data manipulation and analysis              |
| **openpyxl**    | XLSX processing and formatting preservation |
| **Rich**        | Interactive terminal interface              |
| **PyInstaller** | Standalone executable builds                |
| **pytest**      | Automated testing                           |

---

## 📦 Installation

### Requirements

* Python 3.x
* pip
* Git

### Clone the Repository

```bash
git clone https://github.com/zxamin26/data-cleaning-cli.git
cd data-cleaning-cli
```

### Install Dependencies

```bash
pip install -r requirements.txt
```

---

## 🚀 Usage

Run the CLI with:

```bash
python cli.py
```

The interactive interface guides you through:

1. Selecting an input dataset
2. Inspecting the dataset
3. Choosing cleaning operations
4. Reviewing validation results
5. Applying approved transformations
6. Exporting the cleaned dataset
7. Generating a processing report

The application is designed to ask for clarification when an operation could have multiple reasonable interpretations.

---

## 🔄 Example Workflow

```text
Input XLSX / CSV
       │
       ▼
Dataset Inspection
       │
       ▼
Select Cleaning Operations
       │
       ├── Remove empty rows/columns
       ├── Standardize column names
       ├── Normalize whitespace
       ├── Normalize missing values
       └── Remove duplicates (optional)
       │
       ▼
Validation
       │
       ├── Invalid emails
       ├── Invalid phones
       ├── Missing values
       ├── Type mismatches
       └── Outliers
       │
       ▼
Review / Preview
       │
       ▼
Apply Approved Changes
       │
       ▼
Cleaned XLSX / CSV
       │
       ▼
Markdown Processing Report
```

---

## 🧪 Testing

The repository includes tests covering core cleaning functionality and regression cases.

Run the test suite with:

```bash
python -m pytest
```

The project also uses deliberately problematic datasets to test cleaning and validation behavior.

Test cases include:

* Missing values
* Duplicate rows
* Invalid emails
* Invalid phone numbers
* Type inconsistencies
* Statistical outliers
* Formatting inconsistencies
* Regression cases

---

## 📁 Project Structure

```text
data-cleaning-cli/
│
├── cleaner.py              # Data cleaning functionality
├── cli.py                  # Command-line interface
├── extractor.py            # Dataset extraction/inspection
│
├── test_cleaner.py         # Cleaning tests
├── test_regressions.py     # Regression tests
│
├── DataCleanBot.spec       # PyInstaller specification
├── requirements.txt        # Python dependencies
├── README.md
└── .gitignore
```

---

## 📦 Standalone Executable

The project includes a PyInstaller specification file:

```text
DataCleanBot.spec
```

This allows DataCleanBot to be packaged as a standalone executable, making it possible to run the application on systems where Python does not need to be installed separately.

---

## 📈 Current Status

The core **CSV/XLSX cleaning, validation, transformation, merging, and analysis functionality** is implemented and tested against large and deliberately problematic datasets.

The project is still under active development.

### 🔮 Potential Future Improvements

* More validation rules
* Additional file formats
* More advanced data profiling
* Expanded Excel compatibility
* Improved CLI workflows
* Additional automated tests
* More configurable processing pipelines
* More sophisticated anomaly detection

---

## 💡 Why I Built This

I wanted to build something that solves a practical problem rather than another small tutorial project.

Real-world datasets are rarely clean.

They contain inconsistent column names, missing values, duplicate records, malformed entries, unexpected data types, formatting inconsistencies, and other issues that need to be identified before meaningful analysis can take place.

This project started as an experiment in building a reusable data-cleaning workflow and evolved into a more complete command-line application for working with messy CSV and Excel data.

The goal is not simply to **"clean everything automatically"**, but to build a workflow that can **inspect, diagnose, validate, and safely transform data**.

---

## 👨‍💻 Author

**Zamin**

Computer Science Student

**Python • Data Analysis • Automation**

GitHub: [@zxamin26](https://github.com/zxamin26)

---

## ⭐ Contributing

Contributions, suggestions, bug reports, and feature requests are welcome.

If you find a problem or have an idea for improving DataCleanBot, feel free to open an issue or submit a pull request.

---

## 📄 License

This project is currently under active development. License information will be added as the project matures.

