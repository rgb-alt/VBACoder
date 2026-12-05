# VBA Database Expert

A Streamlit application for analyzing and documenting VBA, SQL, ODBC, and Excel-to-database solutions, and for generating starter VBA and data-access code.

## Features

- **VBA Analyzer:** Scores VBA code for security and performance risks.
- **SQL Analyzer:** Reviews queries for common performance and safety issues and explains their structure.
- **ODBC Troubleshooter:** Checks connection strings and diagnoses common connection errors.
- **Database Communication:** Reviews VBA database code for transactions, parameters, and resource cleanup.
- **Excel VBA Generator:** Profiles an uploaded workbook and generates a `.bas` automation module from a plain-language description.
- **Documentation Studio:** Extracts connection rules and schema from documentation, generates matching code, validates code against it, and produces an implementation report.
- **Reports:** Exports analysis history as CSV, and each analysis can be downloaded as a PDF.

All analysis runs locally. The app does not call external services.

## Requirements

- Python 3.x
- Packages listed in `requirements.txt`
- Optional: `pypdf` (PDF upload) and `python-docx` (DOCX upload)

## Run Locally

```bash
py -m pip install -r requirements.txt
py -m streamlit run vbacoder.py
```

Open [http://localhost:8501](http://localhost:8501) in your browser.

## Repository

| File | Description |
| --- | --- |
| `vbacoder.py` | Application source |
| `requirements.txt` | Python dependencies |
| `README.md` | Project documentation |
| `.devcontainer/` | Development container configuration |
