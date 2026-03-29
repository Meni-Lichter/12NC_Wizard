# 12NC Wizard

A Python-based GUI tool for mapping 12NC product codes to commercial numbers with optional price lookups.

## Overview

12NC Wizard automates the process of:
- Parsing bulk 12NC codes from user input
- Looking up corresponding commercial numbers from a dictionary Excel file
- Retrieving prices from an optional price table
- Generating a formatted Excel report

## Features

- **Bulk Input**: Paste multiple 12NC codes at once (12-digit format: `1234 567 89123`)
- **Dictionary Lookup**: Maps 12NC codes to one or more commercial numbers (format: `ABC123`, `ABCD4567`, etc.)
- **Optional Pricing**: Enriches results with pricing data from a separate Excel file
- **Input Validation**: Real-time validation of key and value formats with user feedback
- **Error Handling**: Comprehensive error messages for file issues and invalid data
- **Auto-Generated Reports**: Creates timestamped Excel reports in the same folder as the dictionary file
- **Auto-Open**: Automatically opens the generated report in Excel

## Requirements

- Python 3.x
- pandas
- tkinter (included with Python)

## Usage

1. Run the script: `python 12NC_Wizard.py`
2. Select your dictionary Excel file (sheet named `12NC_Mapping` with columns: `12NC`, `Mapped Items`)
3. Optionally select a price file (requires columns: `Commercial Number`, `Price`)
4. Paste your bulk 12NC keys when prompted
5. Confirm the parsed keys
6. Review the generated report (opens automatically)

## File Formats

**Dictionary Excel File:**
- Sheet name: `12NC_Mapping`
- Column 1: `12NC` (format: `1234 567 89123`)
- Column 2: `Mapped Items` (comma-separated commercial numbers)

**Price Excel File (Optional):**
- Column 1: `Commercial Number` (format: `ABC123`)
- Column 2: `Price` (numeric)

## Output

Report file: `12NC_Wizard_Final_Report_YYYY-MM-DD_HH-MM.xlsx`

Columns:
- **12NC**: Product code (heading rows)
- **Commercial Numbers**: Mapped item or "NO MATCH FOUND"
- **Price**: Price value or "NOT FOUND" (if price file provided)
