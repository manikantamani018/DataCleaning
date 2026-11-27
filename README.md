# Retail Sales Data Cleaning & Dashboard (Python)

A beginner-friendly Data Analyst project using Python, Pandas, NumPy, Matplotlib and Excel.

## Project contents

- `main.py` — complete data-cleaning and dashboard-generation script.
- `data/raw_sales_data.xlsx` — deliberately messy sample Excel input file.
- `requirements.txt` — required Python packages.
- `output/` — generated files appear here after running the script.

## What the script does

1. Loads the Excel file using Pandas.
2. Inspects and converts date/numeric columns.
3. Standardizes text values and removes exact duplicates.
4. Fills missing categorical values with the mode.
5. Fills missing numeric values with the median.
6. Replaces invalid dates with the median valid date.
7. Recalculates sales amount as `Quantity × Unit_Price`.
8. Creates summary tables, Excel charts, KPI cards and a dashboard preview image.

## Run on Windows

Open Command Prompt or PowerShell in this project folder, then run:

```bash
py -m pip install -r requirements.txt
py main.py
```

If `py` does not work, try `python` instead.

## Output

After the script completes, open:

- `output/cleaned_sales_dashboard.xlsx`
- `output/dashboard_preview.png`

The Excel workbook contains Raw_Data, Cleaned_Data, Data_Quality, summary sheets, Dashboard and Dashboard_Preview.

## Important data-quality note

This is synthetic practice data. Imputation choices are examples, not universal rules. For a real business dataset, confirm with stakeholders whether median/mode imputation is appropriate and document all assumptions.
