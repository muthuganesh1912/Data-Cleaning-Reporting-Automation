# Data Cleaning & Reporting Automation

Automates common data-cleaning work and turns messy CSV/XLSX files into cleaned Excel, PDF, and JSON reports.

## What It Does

- Reads `.csv`, `.xlsx`, and `.xls` datasets.
- Standardizes column names and text values.
- Handles missing values using practical defaults:
  - numeric columns: median
  - date columns: earliest available date
  - text/category columns: most common value or `Unknown`
- Removes duplicate rows.
- Produces:
  - cleaned Excel workbook
  - PDF summary report
  - JSON quality report
  - missing-values chart

## Project Structure

```text
backend/
  app.py
  requirements.txt
sample_data/
  messy_sales_data.csv
outputs/
  generated reports appear here
```

## Run The API

```powershell
cd backend
..\.venv\Scripts\python -m pip install -r requirements.txt
..\.venv\Scripts\python -m uvicorn app:app --reload
```

Open:

```text
http://127.0.0.1:8000/docs
```

Use the `/clean-report` endpoint to upload a CSV or Excel file.

## Run From The Command Line

```powershell
cd backend
..\.venv\Scripts\python app.py --input ..\sample_data\messy_sales_data.csv --output-dir ..\outputs
```

After the run, check the `outputs` folder for the cleaned workbook and reports.
