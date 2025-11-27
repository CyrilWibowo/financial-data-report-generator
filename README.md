# Financial Data Report Generator

A Python application for processing and analysing financial data from Excel spreadsheets. This tool aggregates transaction data by branch and account, with specialized handling for tyre-related transactions outputing its result into a corresponding Excel spreadsheet.

## Features

- **Excel Data Processing**: Reads financial data from Excel files with a 'Data' sheet
- **Branch-Level Aggregation**: Groups transactions by month, account unit, and account ID
- **Tyre Transaction Tracking**: Separate filtering and aggregation for tyre-related transactions
- **Multi-Sheet Output**: Generates an organized Excel report with three sheets:
  - `Data`: Detailed transaction records with filters
  - `Balance`: Branch-level balance summaries
  - `Tyre Balance`: Tyre-specific branch balances

## Requirements

- Python 3.x
- pandas
- xlsxwriter

## Installation

1. Clone this repository:
```bash
git clone <repository-url>
cd <repository-name>
```

2. Install required dependencies:
```bash
pip install pandas xlsxwriter openpyxl
```

## Usage

### Using the Executable (Recommended)

1. Double-click `report.exe` to run the application

2. When prompted, enter the path to your Excel file in quotes:
```
USAGE: "FILE_PATH"
"path/to/your/file.xlsx"
```

3. The script will generate `Data Output.xlsx` in the current directory.

### Running from Source

If you prefer to run from the Python source:

```bash
python report.py
```

## Input File Format

Your Excel file must contain a sheet named **'Data'** with the following columns:

| Column Index | Column Name | Description |
|-------------|-------------|-------------|
| 1 | Account | Account ID (integer) |
| 2 | Account Unit 1 | Primary account unit identifier |
| 3 | Account Unit 2 | Secondary account unit (use 'TYRE' for tyre transactions) |
| 7 | Date | Transaction date |
| 9 | Debit | Debit amount |
| 10 | Credit | Credit amount |

The data rows should begin after any header rows, with the first numeric Account ID marking the start of data.

## Output File Structure

### Data Sheet
Contains all processed transactions with the following columns:
- Account
- Account Unit 1
- Account Unit 2
- Date
- Balance (calculated as Debit - Credit)
- Branch Filter (format: `{month}-{accountUnit1}-{accountId}`)
- TyreSense Filter (format: `{month}-{accountUnit1}-{accountId}-TYRE`)

### Balance Sheet
Aggregated balances by branch filter showing total balance for each unique branch.

### Tyre Balance Sheet
Aggregated balances specifically for tyre-related transactions (where Account Unit 2 = 'TYRE').

## How It Works

1. **Data Validation**: Locates the start of data by finding the first integer Account ID
2. **Transaction Processing**: Iterates through each row calculating balances (Debit - Credit)
3. **Branch Aggregation**: Groups transactions by month, account unit, and account ID
4. **Tyre Filtering**: Separately tracks transactions where Account Unit 2 equals 'TYRE'
5. **Report Generation**: Outputs processed data to a multi-sheet Excel file

## Notes

- The application runs in a loop, allowing you to process one file per execution
- Balance calculations use the formula: `Balance = Debit - Credit`
- Branch filters follow the format: `{month}-{accountUnit}-{accountId}`
- Tyre filters append '-TYRE' to the standard branch filter format