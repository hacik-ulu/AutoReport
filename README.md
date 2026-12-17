# AutoReport

AutoReport is a Turkish-language Streamlit dashboard for reviewing CSV and Excel
data, applying explicit cleanup choices, and downloading a formatted Excel report.
It runs locally with no database, accounts, or external APIs.

![AutoReport dashboard showing the sample sales dataset and data quality charts](docs/dashboard.png)

## Run locally

Use Python 3.14.10. Install the runtime requirements into a virtual environment.

```powershell
python -m venv .venv
.\.venv\Scripts\python.exe -m pip install -r requirements.txt
.\.venv\Scripts\python.exe -m streamlit run app.py --server.address 127.0.0.1
```

On macOS and Linux, use `.venv/bin/python` in place of the Windows executable.

## Workflow

1. Upload a CSV or XLSX file, or select **Örnek veriyi aç**. The included sample
   contains 1,000 synthetic 2025 Turkish sales rows, including 15 duplicates and
   deliberately missing values.
2. Review the preview, row and column counts, missing cells, duplicate rows,
   and the percentage of cells with values. Select a numeric column and choose
   sum, average, or count. Count measures non-missing values in that column.
   Charts use monthly groups when dates are available, categories when suitable,
   and a dataset-wide summary otherwise. For XLSX files, select a worksheet.
3. Choose cleanup options and select **Temizlemeyi uygula**. Each run starts
   from the session's original data. Filling uses the median for numeric columns
   and the mode for other columns, with fallbacks of zero and `Bilinmiyor`
   for entirely empty columns. Duplicates retain the first occurrence.
4. The preview opens on **Temizleme sonucu** after cleanup. Switch to the
   original or compare per-column missing counts. Chart changes preserve both
   datasets. Select **Orijinale dön** to clear the result.
5. Download a workbook with summary metrics, per-column missing counts, and the
   current dataset. Excel text is written as literal cells.

CSV supports UTF-8 and Windows-1254 files with commas, semicolons, or tabs.
The first row supplies column names. Uploaded data and results are scoped to
the active Streamlit session. Excel imports use cached cell values.

## Development

`app.py` owns the user interface. `autoreport/data.py` owns parsing, profiling,
and cleanup. `autoreport/report.py` builds the workbook in memory.

```powershell
.\.venv\Scripts\python.exe -m pip install -r requirements-dev.txt
.\.venv\Scripts\python.exe -m pytest -q
```
