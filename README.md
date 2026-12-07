# Customer Data Cleaner

A reusable Python tool that cleans customer datasets from CSV and Excel files, removes duplicate email addresses, standardises customer information, and generates formatted Excel reports.

## Project Overview

Customer datasets often contain duplicate records, inconsistent formatting, and missing values. This tool automates basic customer data cleaning and generates easy-to-understand output files.

## Features

- Supports CSV (`.csv`) and Excel (`.xlsx`) input files.
- Validates file paths and file formats.
- Checks for required columns: `email` and `city`.
- Detects empty datasets and missing values.
- Normalises email addresses by removing extra spaces and converting them to lowercase.
- Removes duplicate non-empty email addresses.
- Standardises city names using title case.
- Generates a cleaned Excel workbook.
- Creates a customer cleaning summary report.
- Formats Excel workbooks with styled headers, borders, alternating row colours, filters, and frozen panes.
- Handles file access errors and unexpected exceptions.

## Technologies Used

- Python
- Pandas
- openpyxl
- pathlib
- datetime

## Project Structure

```text
freelance-python-journey/
│
├── reusable_customer_cleaner.py
├── .gitignore
├── README.md
│
├── data/                 # Input and test datasets (not tracked by Git)
├── output/               # Generated Excel files (not tracked by Git)
├── learning/             # Earlier practice scripts
├── screenshots/          # Project screenshots
└── .venv/                # Python virtual environment
```

## Installation

1. Clone or download this repository.
2. Open the project folder in a terminal.
3. Create and activate a virtual environment:

```powershell
python -m venv .venv
.\.venv\Scripts\Activate.ps1
```

4. Install the required packages:

```powershell
pip install pandas openpyxl
```

## Usage

1. Place your CSV or XLSX input file inside the `data` folder.
2. Run the program:

```powershell
python reusable_customer_cleaner.py
```

3. Enter the input file path when prompted:

```text
Enter the file path: data/customers.csv
```

4. The program generates two Excel files inside the `output` folder:

- `customers_cleaned.xlsx` — cleaned customer dataset.
- `customers_report.xlsx` — summary of the cleaning process.

## Sample Results

Example test execution:

| Metric | Result |
|---|---:|
| Original Records | 6 |
| Duplicate Emails Removed | 1 |
| Cleaned Records | 5 |
| Missing Email Values | 1 |
| Missing City Values | 0 |

*These figures represent one test dataset, not a fixed result for every input.*

## Error Handling

The program checks for:

- Missing input files.
- Unsupported file formats.
- Missing required columns.
- Empty datasets.
- File access and saving errors.

## Future Improvements

- Add a graphical user interface.
- Support additional data-cleaning rules.
- Add configurable duplicate-detection options.
- Generate more detailed data-quality reports.

## Author

Developed as a practical Python project to demonstrate data cleaning, file handling, validation, and Excel report automation.
