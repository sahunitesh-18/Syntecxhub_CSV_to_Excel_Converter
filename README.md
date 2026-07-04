# CSV → Excel Converter

A simple Python command-line tool that reads a CSV file, cleans/normalizes
the data, and exports it to a formatted `.xlsx` Excel file using
**pandas** and **openpyxl**.

Built for **Syntecxhub Internship – Task 3 / Project 1**.

## Features

- Reads CSV and exports to `.xlsx`
- Handles missing values (`--dropna`, `--fillna`)
- Auto-detects and parses date-like columns (e.g. `date`, `dob`, `created_at`)
- Simple column renaming via CLI flag
- CLI flags for input file and output path
- Logging and clear error messages for bad/missing files
- Auto-adjusted column widths + bold header row in output Excel file

## Requirements

```bash
pip install pandas openpyxl
```

## Usage

```bash
python csv_to_excel.py -i data.csv -o data.xlsx
```

### Options

| Flag           | Description                                                        |
|----------------|---------------------------------------------------------------------|
| `-i, --input`  | Path to input CSV file (required)                                   |
| `-o, --output` | Path to output XLSX file (required)                                 |
| `--rename`     | Comma-separated `old:new` column rename pairs                       |
| `--fillna`     | Value to fill missing cells with (e.g. `N/A`, `0`)                   |
| `--dropna`     | Drop rows containing any missing values                             |
| `--sheet-name` | Name of the output sheet (default: `Sheet1`)                        |

### Examples

Basic conversion:
```bash
python csv_to_excel.py -i sample_data.csv -o output.xlsx
```

Rename columns and fill missing values:
```bash
python csv_to_excel.py -i sample_data.csv -o output.xlsx --rename "amount:total_amount" --fillna "N/A"
```

Drop incomplete rows:
```bash
python csv_to_excel.py -i sample_data.csv -o output.xlsx --dropna
```

## Sample Data

`sample_data.csv` is included as a demo file with missing values and a
date column, so you can test the script immediately:

```bash
python csv_to_excel.py -i sample_data.csv -o sample_output.xlsx --fillna "N/A"
```

## Project Structure

```
csv_excel_converter/
├── csv_to_excel.py     # main script
├── sample_data.csv     # sample input file
├── sample_output.xlsx  # example output (generated)
└── README.md
```

## Author

Submitted as part of the Syntecxhub Internship Program – Task 3.
