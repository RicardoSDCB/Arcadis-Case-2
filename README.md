# Risk Assessment Excel Generator

This project is a Python application that reads risk assessment data from an Excel file, processes chemical concentration values, compares them with reference limits (VOR), and generates a fully formatted Risk Assessment table in Excel.

The script also includes a simple graphical interface to select the input file.

---

## Purpose

The system performs the following tasks:

- Reads chemical and concentration data from an Excel worksheet
- Extracts reference values (VOR) from another worksheet
- Compares measured concentrations against reference limits
- Applies conditional formatting (color rules)
- Generates a structured and formatted Excel report
- Automatically adjusts layout, merges cells, and styles the table

---

## Technologies Used

- Python
- openpyxl
- tkinter

---

## Functions Overview

### `table_to_dict(ws)`

Reads raw chemical and concentration data from the worksheet and converts it into a structured dictionary.

**Responsibilities:**
- Reads reference CAS numbers from the `Valores_orientadores` sheet
- Extracts concentration values (C and NC)
- Organizes open and closed environment data
- Returns a dictionary structured for report generation

---

### `generating_excel_table(table, path)`

Creates the Risk Assessment Excel table and populates it with processed data.

**Responsibilities:**
- Creates a new workbook
- Builds the report header
- Inserts CAS numbers and chemical names
- Adds concentration values for open and closed environments
- Compares values to solubility concentration (500)
- Compares values to VOR reference
- Applies conditional formatting (gray fill and colored font)
- Saves the generated Excel file (`Teste.xlsx`)

Returns:
- Workbook
- Worksheet
- Column structure

---

### `formating_table(dict, tuple)`

Applies final layout and visual formatting to the generated Excel report.

**Responsibilities:**
- Moves and reorganizes table position
- Merges header cells
- Adds exposure information
- Aligns all content (centered)
- Adjusts column width automatically
- Removes grid lines
- Applies background colors
- Saves final formatted Excel file

---

### `select_excel_file()`

Opens a file dialog window to allow the user to select the input Excel file.

**Responsibilities:**
- Opens system file explorer
- Filters for Excel files (.xlsx, .xls)
- Returns selected file path

---

## How to Run the Script

### Requirements

- Python 3.8 or higher
- Required libraries:
  - openpyxl
  - tkinter (usually included with Python)

Install openpyxl if needed:

```bash
pip install openpyxl
```

---

## Required Excel Structure

The selected Excel file must contain the following worksheets:

- `Avaliacao_Risco_Case`
- `Valores_orientadores`

These sheets are required for proper data extraction.

---

## Execution

Run the script using:

```bash
python your_script_name.py
```

A file selection window will open.

1. Select your Excel input file.
2. The script will process the data automatically.
3. A new file named `Teste.xlsx` will be generated.

---

## Output

The generated file contains:

- CAS numbers
- Chemical substances of interest
- Effect classification (C / NC)
- Solubility concentration reference (500)
- VOR values
- Open environment concentrations
- Closed environment concentrations
- Automatic comparison results
- Conditional formatting for risk evaluation
- Fully formatted and merged layout

The file is ready for professional reporting and submission.

---

## Notes

- The script overwrites `Teste.xlsx` if it already exists.
- Ensure worksheet names are spelled exactly as required.
- The system assumes a fixed solubility concentration value of 500.
