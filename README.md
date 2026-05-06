# Ncca-finance-dashboard

Python dashboard for NCCA finance operations. It reads the current workbook, turns the main finance tabs into a cleaner web view, and is structured so the data source can move to Google Sheets later.

## What it shows

- Summary cards for income, expenses, balance, claims, and ground records
- Recent bank transactions
- Latest reimbursement claims
- Budget line snapshots from the balance sheet
- Ground usage and umpiring records

## Stack

- `Flask` for the web app
- `openpyxl` for reading the workbook
- Custom HTML/CSS for the UI

## Run locally

1. Install Python 3.11+.
2. Create and activate a virtual environment.
3. Install dependencies:

```bash
pip install -r requirements.txt
```

4. Start the app:

```bash
flask --app app run
```

5. Open `http://127.0.0.1:5000`.

## Workbook configuration

By default the app reads:

`NCCA 2026 Finance Sheet - Internal.xlsx`

If you move or rename the file, set:

```bash
NCCA_WORKBOOK_PATH=/absolute/path/to/workbook.xlsx
```

On Windows PowerShell:

```powershell
$env:NCCA_WORKBOOK_PATH="C:\path\to\workbook.xlsx"
flask --app app run
```

## Google Sheets path later

When you are ready to stop reading the local Excel file:

1. Keep the same logical tabs in Google Sheets.
2. Replace the loader implementation in `dashboard/data_loader.py` with a Google Sheets reader.
3. Leave the Flask routes and templates unchanged.

The current separation is intentional so the UI does not need to be rebuilt when you switch the data source.
