from __future__ import annotations

import re
import io
import html
from datetime import datetime
from typing import Iterable

import pandas as pd
import plotly.express as px
import streamlit as st
from openpyxl import load_workbook
from openpyxl.utils import get_column_letter
from reportlab.lib.enums import TA_CENTER
from reportlab.lib.pagesizes import letter
from reportlab.lib.styles import getSampleStyleSheet, ParagraphStyle
from reportlab.lib.units import inch
from reportlab.platypus import SimpleDocTemplate, Paragraph, Spacer, Table, TableStyle
from reportlab.lib import colors

# Optional document parsers: the app still runs without them, but PDF/DOCX upload is disabled.
try:
    from pypdf import PdfReader
except ImportError:
    PdfReader = None
try:
    import docx as docx_lib
except ImportError:
    docx_lib = None


st.set_page_config(
    page_title="VBA Database Expert",
    page_icon="VB",
    layout="wide",
    initial_sidebar_state="expanded",
)


CUSTOM_CSS = """
<style>
:html, body, [class*="css"] { font-family: "Segoe UI", sans-serif; }
.block-container { padding-top: 2rem; padding-bottom: 2rem; }
[data-testid="stSidebar"] { background: #111827; }
[data-testid="stSidebar"] * { color: #f9fafb; }
[data-testid="stMetric"] {
    background: linear-gradient(145deg, #ffffff, #f8fafc);
    border: 1px solid #e5e7eb;
    border-radius: 14px;
    padding: 16px;
    box-shadow: 0 4px 12px rgba(15,23,42,.05);
}
.hero {
    border-radius: 16px;
    padding: 22px 26px;
    background: linear-gradient(120deg, #172554 0%, #1d4ed8 55%, #38bdf8 100%);
    color: white;
    margin-bottom: 16px;
}
.hero h1 { margin: 0; color: white; font-size: 34px; }
.hero p { margin: 6px 0 0 0; color: #dbeafe; }
.issue-card {
    border-left: 4px solid #ef4444;
    background: #fff7f7;
    border-radius: 8px;
    padding: 10px 12px;
    margin: 6px 0;
}
.success-card {
    border-left: 4px solid #22c55e;
    background: #f0fdf4;
    border-radius: 8px;
    padding: 10px 12px;
    margin: 6px 0;
}
.warning-card {
    border-left: 4px solid #f59e0b;
    background: #fffbeb;
    border-radius: 8px;
    padding: 10px 12px;
    margin: 6px 0;
}
code, pre { background: #f3f4f6 !important; }
.pill {
    display: inline-block;
    padding: 3px 10px;
    margin: 2px 4px 2px 0;
    border-radius: 999px;
    font-size: 12px;
    font-weight: 600;
    background: #e0e7ff;
    color: #1e3a8a;
}
.pill-critical { background: #fee2e2; color: #991b1b; }
.pill-high { background: #ffedd5; color: #9a3412; }
.pill-medium { background: #fef9c3; color: #854d0e; }
.pill-low { background: #e0f2fe; color: #075985; }
.check-pass { color: #166534; font-weight: 600; }
.check-warn { color: #92400e; font-weight: 600; }
.check-fail { color: #991b1b; font-weight: 600; }
</style>
"""
st.markdown(CUSTOM_CSS, unsafe_allow_html=True)


if "history" not in st.session_state:
    st.session_state.history = []
if "theme" not in st.session_state:
    st.session_state.theme = "Light"
if "generator_profile" not in st.session_state:
    st.session_state.generator_profile = None
if "generated_vba" not in st.session_state:
    st.session_state.generated_vba = ""
if "generator_requirements" not in st.session_state:
    st.session_state.generator_requirements = ""
if "doc_profile" not in st.session_state:
    st.session_state.doc_profile = None
if "doc_code" not in st.session_state:
    st.session_state.doc_code = None
if "doc_validation" not in st.session_state:
    st.session_state.doc_validation = None


def masked(text: str) -> str:
    """Redact common password, secret, token, and DSN credential values."""
    patterns = [
        (r'(?i)(password\s*=\s*)([^;]+)', r'\1••••••••'),
        (r'(?i)(pwd\s*=\s*)([^;]+)', r'\1••••••••'),
        (r'(?i)((?:secret|token|api[_-]?key)\s*[=:]\s*)([^,\s]+)', r'\1••••••••'),
    ]
    result = text
    for pattern, replacement in patterns:
        result = re.sub(pattern, replacement, result)
    return result


def add_history(kind: str, title: str, score: int, findings: list[str]) -> None:
    st.session_state.history.insert(0, {
        "time": datetime.now().strftime("%Y-%m-%d %H:%M"),
        "kind": kind,
        "title": title[:70],
        "score": score,
        "findings": len(findings),
    })
    st.session_state.history = st.session_state.history[:25]


def analyze_vba(code: str) -> dict:
    issues: list[str] = []
    fixes: list[str] = []
    score = 100
    lower = code.lower()

    if not code.strip():
        return {"score": 0, "issues": ["No VBA code was provided."], "fixes": ["Paste code or upload a VBA text file."],
                "security": "No data to assess.", "performance": "No data to assess."}

    if re.search(r"(?i)\bExecute\s+", code):
        issues.append("Dynamic SQL may allow SQL injection.")
        fixes.append("Replace Execute/concatenated SQL with parameterized ADO command parameters.")
        score -= 18
    if re.search(r"(?i)(password|pwd)\s*[:=]", code):
        issues.append("Possible hardcoded credential detected.")
        fixes.append("Store credentials securely or prompt for authentication; never place passwords in source.")
        score -= 15
    if re.search(r"(?i)\bOn\s+Error\s+Resume\s+Next\b", code):
        issues.append("On Error Resume Next may hide COM, ODBC, or runtime failures.")
        fixes.append("Use structured error handling and validate object state before cleanup.")
        score -= 10
    if re.search(r"(?i)\bCreateObject\s*\(\s*[\"']ADODB", code) and "set " not in lower:
        issues.append("ADO object creation may not assign and release all references.")
        fixes.append("Declare objects explicitly and set them to Nothing in a cleanup path.")
        score -= 5
    if re.search(r"(?i)\bSelect\b.*\bRange\b|^\s*\.", code, re.M):
        issues.append("Potential worksheet Select/Activate usage or implicit object references.")
        fixes.append("Use direct worksheet/range object references and avoid Select/Activate.")
        score -= 6
    loops = len(re.findall(r"(?i)\bFor\s+(?:Each\s+)?", code))
    if loops:
        issues.append(f"{loops} loop construct(s) detected; row-by-row Excel operations may be slow.")
        fixes.append("Use arrays or Range.Value2 for bulk transfer and minimize crossing the VBA/Excel COM boundary.")
        score -= min(12, loops * 3)
    if re.search(r"(?i)\b(GetRows|CopyFromRecordset)\b", code):
        issues.append("Recordset data is transferred into Excel; verify result size and type.")
        fixes.append("Add cursor and result-size controls; close the recordset after transfer.")
        score -= 2
    if not re.search(r"(?i)\bOption\s+Explicit\b", code):
        issues.append("Option Explicit is missing, increasing typo and undeclared-variable risk.")
        fixes.append("Add Option Explicit and declare all variables and objects.")
        score -= 8
    if not re.search(r"(?i)\bSub\b.*\b\w+\s*\(|\bFunction\b", code):
        issues.append("No clear procedure boundary was identified.")
        fixes.append("Split logic into small, named procedures with a single responsibility.")
        score -= 4
    if re.search(r"(?i)\bDim\s+\w+\s*$", code, re.M):
        issues.append("Some variables may lack explicit VBA types.")
        fixes.append("Use explicit types such as ADODB.Connection, ADODB.Recordset, and Long.")
        score -= 4

    if not issues:
        issues = ["No obvious heuristic findings detected."]
        fixes = ["Continue reviewing procedure boundaries, transaction handling, and database cleanup manually."]

    security = "Review needed" if any("credential" in x.lower() or "sql injection" in x.lower() for x in issues) else "No critical credential or injection finding"
    performance = "Optimization opportunity" if loops or "Excel" in " ".join(issues) else "No major heuristic bottleneck"
    return {
        "score": max(0, score),
        "issues": issues,
        "fixes": fixes,
        "security": security,
        "performance": performance,
    }


def analyze_sql(sql: str) -> dict:
    issues: list[str] = []
    fixes: list[str] = []
    score = 100
    upper = sql.upper()

    if not sql.strip():
        return {"score": 0, "issues": ["No SQL was provided."], "fixes": ["Paste a SQL statement."],
                "security": "No data to assess.", "performance": "No data to assess.",
                "logic": "No query to explain."}

    if re.search(r"\bSELECT\s+\*", sql, re.I):
        issues.append("SELECT * retrieves unnecessary columns.")
        fixes.append("Select only columns required by the report.")
        score -= 8
    if re.search(r"\b(UPDATE|DELETE)\b(?![^;]*\bWHERE\b)", sql, re.I):
        issues.append("UPDATE/DELETE may affect every row; WHERE clause appears missing.")
        fixes.append("Add a specific, indexed predicate and test in a transaction.")
        score -= 20
    if re.search(r"\bWHERE\s+[^;\n]*(?:%'|'%|\bLIKE\s+['\"]%)[^;\n]*", sql, re.I):
        issues.append("Leading wildcard predicate may prevent efficient index seek.")
        fixes.append("Avoid a leading % or use full-text/search-specific indexing.")
        score -= 8
    if re.search(r"\bWHERE\b[^;\n]*\b(?:UPPER|LOWER|CONVERT|CAST)\s*\(", sql, re.I):
        issues.append("Function on a filtered column may reduce index usability.")
        fixes.append("Compare normalized input or use a computed/persisted expression index.")
        score -= 10
    if re.search(r"\bSELECT\b[^;]*\bDISTINCT\b", sql, re.I):
        issues.append("DISTINCT may indicate duplicate joins or a need for deduplication.")
        fixes.append("Verify join cardinality before using DISTINCT and remove unnecessary joins.")
        score -= 5
    if re.search(r"\bFROM\b[^;]*\bJOIN\b", sql, re.I) and not re.search(r"\bON\s+", sql, re.I):
        issues.append("Join ON predicate appears missing.")
        fixes.append("Define explicit JOIN ... ON predicates.")
        score -= 16
    if re.search(r"\bWHERE\b[^;]*\bOR\b", sql, re.I):
        issues.append("Complex OR predicates can complicate index usage.")
        fixes.append("Consider UNION ALL or properly indexed compound predicates.")
        score -= 5
    if re.search(r"\bIN\s*\(\s*SELECT\b", sql, re.I):
        issues.append("IN subquery may need cardinality or NULL handling review.")
        fixes.append("Use EXISTS or JOIN depending on uniqueness and execution-plan evidence.")
        score -= 4
    if re.search(r"(['\"])(?:\w+['\"]?|'?)\s*(?:OR\s+['\"]?\d+['\"]?\s*=\s*['\"]?\d+)", sql, re.I):
        issues.append("Possible SQL injection payload or unsafe string concatenation pattern.")
        fixes.append("Use bound parameters and an allowlist for dynamic identifiers.")
        score -= 18
    if not re.search(r"\b(?:WHERE|JOIN)\b", sql, re.I) and re.search(r"\bFROM\b", sql, re.I):
        issues.append("No WHERE filter was found in a table query.")
        fixes.append("Restrict rows with indexed predicates when appropriate.")
        score -= 5
    if not issues:
        issues = ["No obvious static SQL findings detected."]
        fixes = ["Review the execution plan and compare estimated versus actual row counts."]

    security = "Parameterized-query review recommended" if "' +" in sql or re.search(r"&\s*@", sql) else "No obvious literal-injection pattern"
    performance = "Optimization review recommended" if any("index" in x.lower() or "DISTINCT" in x or "SELECT *" in x for x in issues) else "No obvious static bottleneck"
    logic = explain_sql(sql)
    return {"score": max(0, score), "issues": issues, "fixes": fixes, "security": security,
            "performance": performance, "logic": logic}


def explain_sql(sql: str) -> str:
    parts = []
    upper = sql.upper()
    if re.search(r"\bWITH\b", upper):
        parts.append("A CTE (WITH clause) creates a named temporary result set.")
    if re.search(r"\bSELECT\b", upper):
        parts.append("SELECT determines the output columns or expressions.")
    if re.search(r"\bFROM\b", upper):
        parts.append("FROM identifies the source tables or views.")
    if re.search(r"\bJOIN\b", upper):
        parts.append("JOIN combines related rows according to each ON condition.")
    if re.search(r"\bWHERE\b", upper):
        parts.append("WHERE filters source rows before grouping or aggregation.")
    if re.search(r"\bGROUP\s+BY\b", upper):
        parts.append("GROUP BY aggregates rows sharing grouping values.")
    if re.search(r"\bHAVING\b", upper):
        parts.append("HAVING filters aggregated groups.")
    if re.search(r"\bORDER\s+BY\b", upper):
        parts.append("ORDER BY controls the final result order.")
    return " ".join(parts) if parts else "Unable to determine query structure from the supplied text."


def analyze_workbook(uploaded_file) -> dict:
    data = uploaded_file.getvalue()
    if len(data) > 25 * 1024 * 1024:
        raise ValueError("Workbook exceeds the 25 MB limit.")

    workbook = load_workbook(io.BytesIO(data), data_only=False, keep_vba=uploaded_file.name.lower().endswith(".xlsm"))
    sheets = []
    for worksheet in workbook.worksheets:
        formula_count = sum(
            1
            for row in worksheet.iter_rows()
            for cell in row
            if isinstance(cell.value, str) and cell.value.startswith("=")
        )
        tables = [
            {
                "name": table.name,
                "range": table.ref,
                "columns": [column.name for column in table.tableColumns],
            }
            for table in worksheet.tables.values()
        ]
        sheets.append({
            "name": worksheet.title,
            "used_range": worksheet.calculate_dimension(),
            "max_row": worksheet.max_row,
            "max_column": worksheet.max_column,
            "formula_count": formula_count,
            "tables": tables,
            "visible": worksheet.sheet_state == "visible",
        })

    names = [
        {"name": name.name, "reference": str(name.attr_text)}
        for name in workbook.defined_names.values()
    ]
    return {
        "filename": uploaded_file.name,
        "sheet_count": len(workbook.sheetnames),
        "sheets": sheets,
        "defined_names": names,
    }


def escape_vba_literal(value: str) -> str:
    return value.replace('"', '""')


def sheet_ref(name: str) -> str:
    return f"""ThisWorkbook.Worksheets("{escape_vba_literal(name)}")"""


def find_requested_sheet(profile: dict | None, requirements: str, *, prefer_first: bool = True) -> str:
    """Choose a worksheet named explicitly in the request; otherwise use a sensible default."""
    if not profile or not profile.get("sheets"):
        return "Sheet1"

    names = [sheet["name"] for sheet in profile["sheets"]]
    lowered = requirements.lower()
    for name in names:
        if re.search(rf"(?<![\w]){re.escape(name.lower())}(?![\w])", lowered):
            return name

    return names[0] if prefer_first else (names[1] if len(names) > 1 else names[0])


def find_source_and_target_sheets(profile: dict | None, requirements: str) -> tuple[str, str]:
    if not profile or not profile.get("sheets"):
        return "Sheet1", "Sheet1"

    names = [sheet["name"] for sheet in profile["sheets"]]
    lowered = requirements.lower()

    def name_in(text: str) -> str | None:
        for name in names:
            if re.search(rf"(?<![\w]){re.escape(name.lower())}(?![\w])", text):
                return name
        return None

    from_match = re.search(r"\b(?:from|source(?:\s+sheet)?|worksheet)\s+([^\s,.;]+)", lowered)
    to_match = re.search(r"\b(?:to|into|target(?:\s+sheet)?|worksheet)\s+([^\s,.;]+)", lowered)

    source_text = from_match.group(1) if from_match else ""
    target_text = to_match.group(1) if to_match else ""
    source = name_in(source_text) if source_text else name_in(lowered)
    target = name_in(target_text) if target_text else None

    source = source or names[0]
    target = target or (names[1] if len(names) > 1 and names[1] != source else names[0])
    if target == source and len(names) > 1:
        target = next(name for name in names if name != source)
    return source, target


def generate_vba(profile: dict | None, requirements: str, refinement: str = "") -> dict:
    text = f"{requirements}\n{refinement}".strip().lower()
    if not text:
        return {
            "code": "",
            "explanation": ["Enter automation requirements before generating code."],
            "recommendations": ["Describe the workbook action, source sheet, destination, and expected result."],
            "warnings": ["No requirements were supplied."],
        }

    combined_requirements = f"{requirements}\n{refinement}".strip()
    first_sheet, second_sheet = find_source_and_target_sheets(profile, combined_requirements)
    source = sheet_ref(first_sheet)
    destination = sheet_ref(second_sheet)
    used_range = profile["sheets"][0]["used_range"] if profile else "A1"

    actions = []
    procedure_steps = []
    recommendations = [
        "Back up the workbook before running the generated macro.",
        "Test with a copy of the workbook and a small representative data range.",
        "Restore Application settings even when an error occurs.",
        "Use worksheet and workbook object references instead of ActiveSheet.",
    ]

    if re.search(r"\b(copy|move|transfer|export)\b", text):
        actions.append("bulk_transfer")
        procedure_steps.append("Transfer the source used range into a two-dimensional array.")
        procedure_steps.append("Write the array to the destination range in one operation.")
        procedure_steps.append("Single-cell sources are written directly, since they do not return an array.")
    if re.search(r"\b(format|style|formatting|header|font|color)\b", text):
        actions.append("format")
        procedure_steps.append("Format a bounded range instead of formatting individual cells.")
    if re.search(r"\b(filter|sort|remove duplicates|dedup)\b", text):
        actions.append("filter")
        procedure_steps.append("Apply filtering or sorting to the source table with validated columns.")
    if re.search(r"\b(report|dashboard|summary|total|aggregate)\b", text):
        actions.append("report")
        procedure_steps.append("Create or clear a bounded report range and populate the summary.")
    if re.search(r"\b(protect|password|security)\b", text):
        actions.append("protect")
        procedure_steps.append("Apply protection only after all requested updates are complete.")
    if re.search(r"\b(pdf|print|export)\b", text):
        actions.append("pdf")
        procedure_steps.append("Configure the relevant print area and export it as a PDF.")
    if not actions:
        actions.append("general")
        procedure_steps.append("Apply the requested automation within the detected workbook structure.")

    lines = [
        "Option Explicit",
        "",
        "' Generated from workbook structure by VBA Database Expert.",
        f"' Source worksheet: {escape_vba_literal(first_sheet)}",
        f"' Target worksheet: {escape_vba_literal(second_sheet)}",
        f"Public Sub GeneratedAutomation()",
        "    Dim sourceWs As Worksheet",
        "    Dim targetWs As Worksheet",
        "    Dim sourceRange As Range",
        "    Dim targetRange As Range",
        "    Dim values As Variant",
        "    Dim screenUpdating As Boolean",
        "    Dim calculations As XlCalculation",
        "",
        "    On Error GoTo CleanFail",
        f"    Set sourceWs = {source}",
        f"    Set targetWs = {destination}",
        "    screenUpdating = Application.ScreenUpdating",
        "    calculations = Application.Calculation",
        "    Application.ScreenUpdating = False",
        "    Application.EnableEvents = False",
        "    Application.Calculation = xlCalculationManual",
        "",
        f"    Set sourceRange = sourceWs.Range(\"{used_range}\")",
        "",
    ]

    if "bulk_transfer" in actions:
        lines += [
            "    values = sourceRange.Value2",
            "    Set targetRange = targetWs.Range(\"A1\")",
            "    If IsArray(values) Then",
            "        targetRange.Resize(UBound(values, 1), UBound(values, 2)).Value2 = values",
            "    Else",
            "        targetRange.Value2 = values",
            "    End If",
            "",
        ]

    if "filter" in actions:
        lines += [
            "    sourceWs.AutoFilterMode = False",
            "    ' Add a named field index and criteria to the source table for workbook-specific filtering.",
            "    ' Example: sourceRange.AutoFilter Field:=1, Criteria1:=yourCriteria",
            "",
        ]

    if "format" in actions:
        lines += [
            "    With sourceRange",
            "        .Font.Name = \"Aptos\"",
            "        .Font.Size = 11",
            "        .EntireColumn.AutoFit",
            "    End With",
            "",
        ]

    if "report" in actions:
        lines += [
            "    targetWs.Range(\"A1\").CurrentRegion.ClearFormats",
            "    targetWs.Range(\"A1\").Value = \"Summary Report\"",
            "    targetWs.Range(\"A1\").Font.Bold = True",
            "",
        ]

    if "pdf" in actions:
        lines += [
            "    targetWs.ExportAsFixedFormat Type:=xlTypePDF, Filename:=ThisWorkbook.Path & Application.PathSeparator & \"AutomationReport.pdf\", OpenAfterPublish:=False",
            "",
        ]

    if "protect" in actions:
        lines += [
            "    targetWs.Protect Password:=vbNullString",
            "",
        ]

    if "general" in actions:
        lines += [
            "    ' Replace this step with the workbook-specific action described in the requirements.",
            "",
        ]

    lines += [
        "CleanExit:",
        "    Application.ScreenUpdating = screenUpdating",
        "    Application.EnableEvents = True",
        "    Application.Calculation = calculations",
        "    Set targetRange = Nothing",
        "    Set sourceRange = Nothing",
        "    Set targetWs = Nothing",
        "    Set sourceWs = Nothing",
        "    Exit Sub",
        "",
        "CleanFail:",
        "    Dim message As String",
        "    message = \"Automation failed. Error \" & CStr(Err.Number) & \": \" & Err.Description",
        "    MsgBox message, vbCritical, \"Generated Automation\"",
        "    Resume CleanExit",
        "End Sub",
    ]

    warnings = []
    if profile:
        if re.search(r"\bfilter\b|\bsort\b|\bremove duplicates\b", text) and not any(
            sheet["tables"] for sheet in profile["sheets"]
        ):
            warnings.append("No Excel tables were detected. The filtering step may require a named range or column position.")
        if re.search(r"\bpdf\b|\bexport\b", text):
            warnings.append("Confirm the workbook print area and PDF output folder permissions.")
        if first_sheet == second_sheet:
            warnings.append("Source and target resolve to the same worksheet. Confirm that copying to A1 will not overwrite source data.")
        if not any(sheet["name"] == first_sheet for sheet in profile["sheets"]):
            warnings.append(f"The detected source worksheet '{first_sheet}' was not found in the workbook.")

    explanation = [
        "The macro disables screen updates, events, and automatic calculation for faster execution.",
        "It opens explicit workbook worksheets derived from the uploaded workbook structure.",
        "The source range is read and written as an array instead of updating individual cells.",
        "A centralized CleanExit restores Excel application settings.",
        "CleanFail reports the VBA error number and description, then resumes cleanup.",
    ] + procedure_steps

    return {
        "code": "\n".join(lines),
        "explanation": explanation,
        "recommendations": recommendations,
        "warnings": warnings or ["No critical workbook-compatibility warnings detected."],
    }


def analyze_odbc(connection: str) -> dict:
    issues: list[str] = []
    fixes: list[str] = []
    score = 100
    lower = connection.lower()

    if not connection.strip():
        return {"score": 0, "issues": ["No connection string was provided."], "fixes": ["Paste a DSN or DSN-less connection string."],
                "security": "No data to assess.", "performance": "No data to assess."}

    if "dsn=" in lower:
        issues.append("A DSN-based connection depends on a locally configured data source.")
        fixes.append("Verify 32-bit/64-bit driver architecture and the system DSN on each workstation.")
        score -= 5
    if not re.search(r"(?i)(trusted_connection|integrated security|authentication|uid|user\s*id)", connection):
        issues.append("Authentication configuration is not clearly specified.")
        fixes.append("Prefer Windows/managed identity authentication where possible.")
        score -= 8
    if re.search(r"(?i)(password|pwd)\s*=", connection):
        issues.append("Credential is present in the connection string.")
        fixes.append("Remove plaintext passwords and use Windows authentication or a secure secret store.")
        score -= 20
    if "encrypt=" not in lower and "encrypt " not in lower:
        issues.append("Encryption setting was not detected.")
        fixes.append("Enable encryption and certificate trust validation according to your SQL Server policy.")
        score -= 8
    if "trustservercertificate=true" in lower or "trustservercertificate = true" in lower:
        issues.append("TrustServerCertificate=True disables server certificate validation.")
        fixes.append("Use TrustServerCertificate=False and install a trusted CA certificate.")
        score -= 12
    if not re.search(r"(?i)(server|host|data source)\s*=", connection):
        issues.append("Server or host name is missing.")
        fixes.append("Add Server= or Host= and verify DNS/network reachability.")
        score -= 12
    if re.search(r"(?i)(timeout\s*=\s*0|login timeout\s*=\s*0)", connection):
        issues.append("Unlimited login timeout may make failures appear hung.")
        fixes.append("Set a bounded login timeout, for example Login Timeout=30.")
        score -= 5
    if re.search(r"(?i)provider\s*=\s*[^;]*(access|excel)", connection):
        issues.append("Local file provider detected; architecture and file locking may matter.")
        fixes.append("Use the matching 32/64-bit provider and a supported file location.")
        score -= 4
    if not issues:
        issues = ["No obvious static connection-string findings detected."]
        fixes = ["Test with the least-privileged account and verify driver/provider architecture."]

    security = "Credential or certificate review required" if "Credential" in " ".join(issues) or "certificate" in " ".join(issues).lower() else "No critical static secret finding"
    performance = "Connection timeout review" if "timeout" in " ".join(issues).lower() else "No major static performance finding"
    return {"score": max(0, score), "issues": issues, "fixes": fixes,
            "security": security, "performance": performance}


def make_pdf(title: str, report: dict) -> bytes:
    buffer = io.BytesIO()
    doc = SimpleDocTemplate(buffer, pagesize=letter, rightMargin=0.65*inch, leftMargin=0.65*inch,
                            topMargin=0.65*inch, bottomMargin=0.65*inch)
    styles = getSampleStyleSheet()
    styles.add(ParagraphStyle(name="ReportTitle", parent=styles["Title"], alignment=TA_CENTER,
                              textColor=colors.HexColor("#172554"), fontSize=20, leading=24))
    story = [Paragraph(title, styles["ReportTitle"]), Spacer(1, 12)]
    story.append(Paragraph(f"<b>Overall Score:</b> {report['score']}/100", styles["Heading2"]))
    story.append(Paragraph(f"<b>Security:</b> {html.escape(report['security'])}", styles["Normal"]))
    story.append(Paragraph(f"<b>Performance:</b> {html.escape(report['performance'])}", styles["Normal"]))
    story.append(Spacer(1, 8))
    story.append(Paragraph("Issues Detected", styles["Heading2"]))
    for issue in report["issues"]:
        story.append(Paragraph("&bull; " + html.escape(issue), styles["Normal"]))
    story.append(Spacer(1, 8))
    story.append(Paragraph("Recommended Fixes", styles["Heading2"]))
    for fix in report["fixes"]:
        story.append(Paragraph("&bull; " + html.escape(fix), styles["Normal"]))
    if "logic" in report:
        story.append(Spacer(1, 8))
        story.append(Paragraph("Query Logic", styles["Heading2"]))
        story.append(Paragraph(html.escape(report["logic"]), styles["Normal"]))
    story.append(Spacer(1, 12))
    story.append(Paragraph("Generated by VBA Database Expert", styles["Italic"]))
    doc.build(story)
    return buffer.getvalue()


def score_badge(score: int) -> str:
    if score >= 85:
        return "Healthy"
    if score >= 70:
        return "Review"
    return "Critical"


def render_report(report: dict, pdf_title: str) -> None:
    c1, c2, c3 = st.columns(3)
    c1.metric("Overall Score", f"{report['score']}/100", score_badge(report["score"]))
    c2.metric("Security", "Attention" if "review" in report["security"].lower() or "required" in report["security"].lower() else "OK")
    c3.metric("Performance", "Review" if "review" in report["performance"].lower() or "optimization" in report["performance"].lower() else "OK")

    st.subheader("Key Findings")
    for issue in report["issues"]:
        cls = "warning-card" if "missing" in issue.lower() or "may" in issue.lower() else "issue-card"
        st.markdown(f'<div class="{cls}">{html.escape(issue)}</div>', unsafe_allow_html=True)

    st.subheader("Recommended Fixes")
    for fix in report["fixes"]:
        st.markdown(f'<div class="success-card">{html.escape(fix)}</div>', unsafe_allow_html=True)

    st.subheader("Assessment")
    a, b = st.columns(2)
    a.info(f"**Security:** {report['security']}")
    b.info(f"**Performance:** {report['performance']}")

    pdf = make_pdf(pdf_title, report)
    st.download_button("Download PDF Report", data=pdf, file_name="vba_database_expert_report.pdf",
                       mime="application/pdf")


def decode_upload(data: bytes) -> str:
    """Decode uploaded text; VBA exports are usually cp1252, so fall back when UTF-8 fails."""
    try:
        return data.decode("utf-8-sig")
    except UnicodeDecodeError:
        return data.decode("cp1252", errors="replace")


def code_editor(label: str, key: str, language: str = "vb") -> str:
    return st.text_area(label, height=330, key=key, placeholder="Paste code here...")


# ---------------------------------------------------------------------------
# Documentation Studio: extraction, analysis, code generation, validation
# ---------------------------------------------------------------------------

MAX_DOC_BYTES = 25 * 1024 * 1024
SEVERITY_PENALTY = {"Critical": 20, "High": 12, "Medium": 6, "Low": 2}
STOP_WORDS = {"the", "a", "an", "this", "your", "each", "record", "records", "data", "all", "any",
              "its", "table", "new", "existing", "one", "that", "it", "same"}
SQL_KEYWORDS = {"TOP", "DISTINCT", "NULL", "COUNT", "SUM", "MIN", "MAX", "AVG", "CASE", "WHEN", "THEN",
                "ELSE", "END", "CAST", "CONVERT", "GETDATE", "SYSDATETIME", "AS", "AND", "OR", "NOT",
                "IS", "IN", "LIKE", "BETWEEN", "ORDER", "GROUP", "BY", "WHERE", "SET", "VALUES", "FROM",
                "SELECT", "INSERT", "UPDATE", "DELETE", "INTO", "JOIN", "ON", "DATEADD", "DAY", "ASC", "DESC"}
ADO_TYPE_MAP = {
    "bigint": "adBigInt", "int": "adInteger", "smallint": "adSmallInt", "tinyint": "adUnsignedTinyInt",
    "bit": "adBoolean", "decimal": "adNumeric", "numeric": "adNumeric", "money": "adCurrency",
    "smallmoney": "adCurrency", "float": "adDouble", "real": "adSingle", "date": "adDBDate",
    "datetime": "adDBTimeStamp", "datetime2": "adDBTimeStamp", "smalldatetime": "adDBTimeStamp",
    "uniqueidentifier": "adGUID", "char": "adChar", "varchar": "adVarChar", "text": "adLongVarChar",
    "nchar": "adWChar", "nvarchar": "adVarWChar", "ntext": "adLongVarWChar",
    "varbinary": "adVarBinary", "binary": "adBinary",
}
STRING_ADO = {"adVarChar", "adVarWChar", "adChar", "adWChar"}
PROVIDER_RE = re.compile(
    r"(?i)\b(MSOLEDBSQL\d*|SQLOLEDB|SQLNCLI\d*|ODBC Driver \d+ for SQL Server|"
    r"Microsoft\.ACE\.OLEDB\.\d+\.\d+|Microsoft\.Jet\.OLEDB\.4\.0|PostgreSQL Unicode(?:\(x64\))?|"
    r"MySQL ODBC \d\.\d+ Driver)"
)
CONN_KEY_RE = re.compile(
    r"(?i)\b(Provider|Data\s*Source|Server|Initial\s*Catalog|Database|DSN|Driver|Trusted_Connection|"
    r"Integrated\s*Security|User\s*ID|UID|Encrypt|TrustServerCertificate)\s*="
)
AUTH_PATTERNS = [
    ("Windows / integrated authentication",
     r"trusted_connection\s*=\s*(yes|true)|integrated\s*security\s*=\s*(sspi|true|yes)|windows\s+authentication|kerberos"),
    ("SQL Server login (user ID and password)",
     r"\buid\s*=|user\s*id\s*=|username|user\s*name|\bpwd\s*=|password\s*=|sql\s+(server\s+)?(login|authentication)"),
    ("Azure AD / Entra ID", r"azure\s*ad|entra\s*id|azure\s+active\s+directory|active\s+directory\s+(password|integrated)"),
    ("OAuth 2.0 / bearer token", r"oauth|bearer\s+token|access\s+token"),
    ("API key header", r"api[_\- ]?key|x-api-key"),
    ("Client certificate", r"client\s+certificate|certificate\s+authentication|mutual\s+tls|\bmtls\b"),
]
PROTOCOL_PATTERNS = [
    ("ODBC", r"\bodbc\b"), ("OLE DB", r"ole\s*db"), ("ADO", r"\bADODB\b|\bADO\b"),
    ("JDBC", r"\bjdbc\b"), ("ADO.NET", r"ado\.net"), ("REST / HTTPS", r"\brest(ful)?\b|https?://"),
    ("SOAP / WSDL", r"\bsoap\b|\bwsdl\b"), ("TLS / SSL", r"\btls\b|\bssl\b"), ("TCP/IP", r"tcp/ip|\btcp\b"),
]


# ----- extraction -----------------------------------------------------------

def extract_document_text(name: str, data: bytes) -> str:
    lower = name.lower()
    if lower.endswith(".pdf"):
        if PdfReader is None:
            raise ValueError("PDF support needs the pypdf package (pip install pypdf).")
        reader = PdfReader(io.BytesIO(data))
        return "\n".join((page.extract_text() or "") for page in reader.pages)
    if lower.endswith(".docx"):
        if docx_lib is None:
            raise ValueError("DOCX support needs python-docx (pip install python-docx).")
        document = docx_lib.Document(io.BytesIO(data))
        parts = [paragraph.text for paragraph in document.paragraphs]
        for table in document.tables:
            for row in table.rows:
                parts.append("| " + " | ".join(cell.text.strip() for cell in row.cells) + " |")
        return "\n".join(parts)
    if lower.endswith((".html", ".htm")):
        raw = decode_upload(data)
        raw = re.sub(r"(?is)<(script|style).*?</\1>", " ", raw)
        raw = re.sub(r"(?i)</t[dh]>", " | ", raw)
        raw = re.sub(r"(?i)</tr>|<br\s*/?>|</p>|</h\d>|</li>", "\n", raw)
        return html.unescape(re.sub(r"<[^>]+>", "", raw))
    return decode_upload(data)


# ----- schema parsing -------------------------------------------------------

def split_top_level(body: str) -> list[str]:
    """Split on commas that are not inside parentheses, e.g. DECIMAL(10,2)."""
    parts, depth, current = [], 0, []
    for ch in body:
        if ch == "(":
            depth += 1
        elif ch == ")":
            depth -= 1
        if ch == "," and depth == 0:
            parts.append("".join(current))
            current = []
        else:
            current.append(ch)
    parts.append("".join(current))
    return [p.strip() for p in parts if p.strip()]


def _unbracket(name: str) -> str:
    return name.strip().strip("[]`\"").strip()


def normalize_ident(name: str) -> str:
    return _unbracket(name.split(".")[-1]).lower()


def qualify(table: str) -> str:
    return ".".join(f"[{_unbracket(p)}]" for p in table.split(".") if _unbracket(p))


def safe_ident(table: str) -> str:
    return re.sub(r"\W", "", _unbracket(table.split(".")[-1])) or "Table"


def snake(name: str) -> str:
    return re.sub(r"\W", "_", name).strip("_").lower()


def pascal(name: str) -> str:
    return "".join(p.capitalize() for p in re.split(r"\W+", name) if p)


def parse_sql_type(raw: str) -> tuple[str, int | None]:
    m = re.match(r"\s*(\w+)\s*(?:\(\s*(\w+)[^)]*\))?", raw or "")
    if not m:
        return "nvarchar", None
    size = int(m.group(2)) if m.group(2) and m.group(2).isdigit() else None
    return m.group(1).lower(), size


def parse_create_tables(text: str) -> dict:
    tables = {}
    for m in re.finditer(r"CREATE\s+TABLE\s+([\[\]\w\.]+)\s*\((.*?)\)\s*;", text, re.I | re.S):
        name = _unbracket(m.group(1))
        body = m.group(2)
        pk_cols = set()
        for group in re.findall(r"PRIMARY\s+KEY\s*\(([^)]*)\)", body, re.I):
            pk_cols.update(_unbracket(c).lower() for c in group.split(","))
        columns = []
        for item in split_top_level(body):
            if re.match(r"(?i)(CONSTRAINT|PRIMARY|FOREIGN|UNIQUE|CHECK|KEY|INDEX)\b", item):
                continue
            cm = re.match(r"[\[`\"]?(\w+)[\]`\"]?\s+(\w+(?:\s*\([^)]*\))?)(.*)$", item, re.S)
            if not cm:
                continue
            cname, ctype, rest = cm.group(1), cm.group(2), cm.group(3)
            columns.append({
                "name": cname,
                "type": ctype.strip(),
                "nullable": not re.search(r"NOT\s+NULL", rest, re.I),
                "pk": bool(re.search(r"PRIMARY\s+KEY", rest, re.I)) or cname.lower() in pk_cols,
            })
        if columns:
            tables[name] = columns
    return tables


def parse_pipe_tables(text: str) -> dict:
    """Parse markdown-style tables with Column/Field and Type headers under a table heading."""
    tables: dict[str, list[dict]] = {}
    current = None
    header = None
    idx: dict = {}
    for raw in text.splitlines():
        line = raw.strip().replace("**", "")
        heading = (re.match(r"^#{1,6}\s+(?:table\s*:?\s*)?([A-Za-z_][\w\.]*)\s*$", line, re.I)
                   or re.match(r"^table\s*:\s*([A-Za-z_][\w\.]*)", line, re.I))
        if heading:
            current, header = heading.group(1), None
            continue
        if "|" not in line:
            header = None
            continue
        cells = [c.strip().strip("`") for c in line.strip().strip("|").split("|")]
        if all(re.fullmatch(r":?-{2,}:?", c) for c in cells if c):
            continue
        lowered = [c.lower() for c in cells]
        if header is None:
            name_i = next((i for i, c in enumerate(lowered) if re.search(r"column|field|name", c)), None)
            type_i = next((i for i, c in enumerate(lowered) if "type" in c), None)
            if name_i is not None and type_i is not None:
                header = lowered
                idx = {
                    "name": name_i,
                    "type": type_i,
                    "null": next((i for i, c in enumerate(lowered) if "null" in c), None),
                    "key": next((i for i, c in enumerate(lowered) if re.search(r"\bkey\b|\bpk\b|primary", c)), None),
                }
            continue
        def cell(i):
            return cells[i].lower() if i is not None and i < len(cells) else ""
        name_cell = cells[idx["name"]] if idx["name"] < len(cells) else ""
        type_cell = cells[idx["type"]] if idx["type"] < len(cells) else ""
        if not name_cell or not type_cell:
            continue
        null_cell = cell(idx["null"])
        key_cell = cell(idx["key"])
        if current is None:
            current = f"Table_{len(tables) + 1}"
        tables.setdefault(current, []).append({
            "name": _unbracket(name_cell),
            "type": type_cell,
            "nullable": not (null_cell in ("no", "n", "false") or "not null" in null_cell),
            "pk": bool(re.search(r"\bpk\b|primary", key_cell)),
        })
    return tables


def parse_column_spec(text: str) -> list[dict]:
    """Manual column entry: 'Id:int:pk, Name:nvarchar(100)'."""
    columns = []
    for part in split_top_level(text):
        bits = [b.strip() for b in part.split(":") if b.strip()]
        if not bits:
            continue
        pk = any(b.lower() == "pk" for b in bits[2:])
        columns.append({"name": bits[0], "type": bits[1] if len(bits) > 1 else "nvarchar(255)",
                        "nullable": not pk, "pk": pk})
    return columns


def pick_key(columns: list[dict]) -> dict | None:
    for c in columns:
        if c["pk"]:
            return c
    for c in columns:
        if c["name"].lower() == "id" or c["name"].lower().endswith("id"):
            return c
    return None


def is_identity(column: dict, key: dict | None) -> bool:
    return column is key and parse_sql_type(column["type"])[0] in ("int", "bigint", "smallint", "tinyint")


# ----- connection parsing ---------------------------------------------------

def find_connection_strings(text: str) -> list[str]:
    found: list[str] = []
    for raw in text.splitlines():
        line = raw.strip().strip("`'\"-*• ")
        if line.count("=") >= 2 and ";" in line and CONN_KEY_RE.search(line) and line not in found:
            found.append(line)
    return found[:10]


def parse_connection(conn: str) -> dict:
    out = {}
    for part in conn.split(";"):
        if "=" in part:
            key, value = part.split("=", 1)
            out[key.strip().lower().replace(" ", "")] = value.strip()
    return out


def detect_engine(text: str) -> str:
    checks = [
        ("SQL Server", r"sql\s*server|mssql|t-sql|tsql|\bdbo\."),
        ("PostgreSQL", r"postgres"),
        ("MySQL / MariaDB", r"mysql|mariadb"),
        ("Oracle", r"oracle"),
        ("Microsoft Access / Jet", r"\bjet\b|access database|\.accdb|\.mdb"),
    ]
    for name, pattern in checks:
        if re.search(pattern, text, re.I):
            return name
    return "Not identified"


# ----- analysis -------------------------------------------------------------

def integration_issues(profile: dict, text: str) -> list[dict]:
    issues: list[dict] = []

    def add(severity: str, title: str, recommendation: str) -> None:
        issues.append({"severity": severity, "title": title, "recommendation": recommendation})

    if not profile["connection_strings"]:
        add("High", "No connection string found in the documentation",
            "Add a sample connection string or DSN setup steps so generated code can be checked against them.")
    if not profile["auth_methods"]:
        add("Critical", "Authentication method is not documented",
            "Document the login method (Windows, SQL login, Entra ID, OAuth, API key) before deployment.")
    elif len(profile["auth_methods"]) > 1:
        add("Low", "Several authentication methods are documented",
            "Confirm which one applies to this integration; the generated code uses the Windows method when available.")
    if re.search(r"(?i)(password|pwd)\s*=\s*(?!your|<|\{|\*|•|x{3})[^;\s]{2,}", text):
        add("Critical", "A plaintext password appears in the documentation",
            "Rotate the credential and replace it with a secure store reference or environment variable.")
    if re.search(r"(?i)trustservercertificate\s*=\s*(true|yes)", text):
        add("Critical", "TrustServerCertificate=True disables certificate validation",
            "Use a trusted server certificate and set TrustServerCertificate=False.")
    if re.search(r"(?i)encrypt\s*=\s*(no|false|optional)", text):
        add("High", "Encryption is disabled in the documentation",
            "Set Encrypt=yes or require TLS for every connection.")
    elif not re.search(r"(?i)encrypt\s*=|\btls\b|\bssl\b|https", text):
        add("Medium", "Encryption / TLS is not documented",
            "Document the transport encryption requirement for this database or API.")
    if re.search(r"(?i)SQLOLEDB|SQLNCLI", text):
        add("High", "Deprecated provider referenced (SQLOLEDB or SQLNCLI)",
            "Use MSOLEDBSQL (OLE DB) or ODBC Driver 18 for SQL Server.")
    if re.search(r"ODBC Driver 1[0-7]\b", text):
        add("Medium", "Older ODBC driver version referenced",
            "Upgrade to ODBC Driver 18; note that it defaults to Encrypt=yes.")
    if re.search(r"(?i)\bdsn\s*=", text) or "system dsn" in text.lower():
        add("Low", "DSN-based connection depends on each workstation",
            "Prefer DSN-less connection strings; match the Office and driver bitness (32/64-bit).")
    if profile["endpoints"]:
        if not re.search(r"(?i)paginat|page|cursor|limit", text):
            add("Medium", "REST endpoints without documented pagination",
                "Confirm paging rules and handle partial result sets in the client.")
        if not re.search(r"(?i)rate\s*limit|throttl|429", text):
            add("Low", "No rate-limit guidance for the API",
                "Retry with backoff and respect HTTP 429 responses.")
        if not re.search(r"(?i)\b40[13]\b|unauthori[sz]ed|forbidden", text):
            add("Low", "API error responses are not documented",
                "Document status codes and handle 401, 403, 404, and 500 explicitly.")
    if profile["schema"]:
        no_key = [t for t, cols in profile["schema"].items() if not any(c["pk"] for c in cols)]
        if no_key:
            shown = ", ".join(no_key[:6]) + (" ..." if len(no_key) > 6 else "")
            add("Medium", f"No primary key documented for: {shown}",
                "Identify a unique key before implementing UPDATE or DELETE; otherwise rows may be overwritten.")
        legacy = [f"{t}.{c['name']}" for t, cols in profile["schema"].items() for c in cols
                  if parse_sql_type(c["type"])[0] in ("text", "ntext", "image")]
        if legacy:
            add("Low", "Legacy large-object types in use",
                "Consider varchar(max) or nvarchar(max); test transfer size with ADO adLongVarChar.")
    else:
        add("Medium", "No table schema could be extracted",
            "Include CREATE TABLE statements, or markdown tables with Column and Type headers, for schema-aware code.")
    if profile["engine"] == "Not identified":
        add("Low", "Database engine not identified",
            "Document the engine and version so the correct driver can be chosen.")
    return issues


def implementation_steps(profile: dict) -> list[str]:
    total_cols = sum(len(c) for c in profile["schema"].values())
    steps = [
        f"Confirm the target engine ({profile['engine']}) and install the matching driver or provider.",
        "Match the Office or Python process bitness (32-bit or 64-bit) to the installed driver.",
    ]
    if profile["auth_methods"]:
        steps.append("Use the documented authentication method: " + "; ".join(profile["auth_methods"]) + ".")
    else:
        steps.append("Obtain the authentication method from the database or API owner; it is not documented.")
    steps.append("Keep credentials out of source code (Windows Credential Manager, environment variables, or a secret store).")
    steps.append("Build the connection string from the documented server, database, and encryption settings.")
    steps.append("Open the connection with a bounded timeout and confirm a simple read (SELECT 1 or a health endpoint).")
    if profile["schema"]:
        steps.append(f"Map {len(profile['schema'])} documented table(s) and {total_cols} column(s) to your objects.")
    steps.append("Implement CRUD with parameterized commands; never concatenate user input into SQL.")
    steps.append("Wrap multi-step writes in a transaction and release connections and recordsets in a cleanup path.")
    steps.append("Validate generated code against the documentation and resolve every FAIL before deployment.")
    steps.append("Test against a non-production copy and record the results in the implementation report.")
    return steps


def analyze_documentation(text: str, sources: list[str]) -> dict:
    conn_lines = find_connection_strings(text)
    parsed = {}
    if conn_lines:
        parsed = {k: v for k, v in parse_connection(conn_lines[0]).items()
                  if k not in ("password", "pwd")}
    profile = {
        "sources": sources,
        "engine": detect_engine(text),
        "connection_strings": [masked(c) for c in conn_lines],
        "parsed_connection": parsed,
        "auth_methods": [label for label, pat in AUTH_PATTERNS if re.search(pat, text, re.I)],
        "protocols": [label for label, pat in PROTOCOL_PATTERNS if re.search(pat, text, re.I)],
        "providers": list(dict.fromkeys(m.group(0) for m in PROVIDER_RE.finditer(text))),
        "ports": sorted(set(re.findall(r"(?i)\bport\s*[:=]?\s*(\d{2,5})\b", text)), key=int),
        "endpoints": [list(e) for e in dict.fromkeys(
            re.findall(r"\b(GET|POST|PUT|PATCH|DELETE)\s+(/[^\s'\"`<>]+)", text))],
        "base_urls": list(dict.fromkeys(re.findall(r"https?://[^\s'\"`<>)]+", text)))[:5],
        "schema": {**parse_create_tables(text), **parse_pipe_tables(text)},
        "word_count": len(text.split()),
    }
    profile["issues"] = integration_issues(profile, text)
    profile["score"] = max(0, 100 - sum(SEVERITY_PENALTY[i["severity"]] for i in profile["issues"]))
    profile["steps"] = implementation_steps(profile)
    return profile


# ----- code generation ------------------------------------------------------

def build_crud(table: str, columns: list[dict], named: bool) -> dict:
    """Return {operation: (sql, [column params in placeholder order])}.
    named=True uses @Name placeholders (T-SQL); named=False uses ? (ADO, pyodbc)."""
    key = pick_key(columns)

    def ph(name: str) -> str:
        return "@" + name if named else "?"

    tbl = qualify(table)
    writable = [c for c in columns if not is_identity(c, key)]
    non_key = [c for c in writable if c is not key]
    cols_sql = ", ".join(f"[{c['name']}]" for c in columns) or "*"
    stmts = {"select_all": (f"SELECT TOP (100) {cols_sql} FROM {tbl};", [])}
    if key is not None:
        kname = key["name"]
        where = f"[{kname}] = {ph(kname)}"
        stmts["select_by_key"] = (f"SELECT {cols_sql} FROM {tbl} WHERE {where};", [key])
        if non_key:
            set_sql = ", ".join(f"[{c['name']}] = {ph(c['name'])}" for c in non_key)
            stmts["update"] = (f"UPDATE {tbl} SET {set_sql} WHERE {where};", non_key + [key])
        stmts["delete"] = (f"DELETE FROM {tbl} WHERE {where};", [key])
    if writable:
        names = ", ".join(f"[{c['name']}]" for c in writable)
        marks = ", ".join(ph(c["name"]) for c in writable)
        stmts["insert"] = (f"INSERT INTO {tbl} ({names}) VALUES ({marks});", writable)
    return stmts


def build_connection_string(profile: dict, flavor: str) -> str:
    conn = profile.get("parsed_connection", {})
    server = conn.get("server") or conn.get("datasource") or "YOUR_SERVER"
    database = conn.get("database") or conn.get("initialcatalog") or "YOUR_DATABASE"
    auth = profile.get("auth_methods", [])
    windows = any("Windows" in a for a in auth) or not auth
    providers = profile.get("providers", [])
    if flavor == "ado":
        provider = next((p for p in providers if re.match(r"(?i)msoledbsql|sqloledb", p)), "MSOLEDBSQL")
        parts = [f"Provider={provider}", f"Data Source={server}", f"Initial Catalog={database}"]
        if windows:
            parts.append("Integrated Security=SSPI")
        else:
            parts += ["User ID=YOUR_USER", "Password=YOUR_PASSWORD"]
        parts += ["Encrypt=yes", "TrustServerCertificate=no"]
        return ";".join(parts) + ";"
    driver = conn.get("driver", "").strip("{}") or next(
        (p for p in providers if "ODBC Driver" in p), "ODBC Driver 18 for SQL Server")
    parts = [f"Driver={{{driver}}}", f"Server={server}", f"Database={database}"]
    if windows:
        parts.append("Trusted_Connection=yes")
    else:
        parts += ["UID=YOUR_USER", "PWD=YOUR_PASSWORD"]
    parts += ["Encrypt=yes", "TrustServerCertificate=no"]
    return ";".join(parts) + ";"


def vba_type_for(column: dict) -> tuple[str, int]:
    base, size = parse_sql_type(column["type"])
    ado = ADO_TYPE_MAP.get(base, "adVarWChar")
    return ado, (size or 255) if ado in STRING_ADO else 0


def vba_sql_assign(target: str, sql: str) -> list[str]:
    """VBA lines cannot exceed ~1023 characters, so long SQL is split with line continuations."""
    chunks = [sql[i:i + 180] for i in range(0, len(sql), 180)] or [""]
    parts = ['"' + c.replace('"', '""') + '"' for c in chunks]
    if len(parts) == 1:
        return [f"    {target} = {parts[0]}"]
    out = [f"    {target} = {parts[0]} & _"]
    out += [f"        {p} & _" for p in parts[1:-1]]
    out.append(f"        {parts[-1]}")
    return out


def _vba_arg(column: dict) -> str:
    return "p" + re.sub(r"\W", "", column["name"])


def _vba_proc(name: str, sql: str, params: list[dict], returns_rs: bool) -> list[str]:
    args = ", ".join(f"ByVal {_vba_arg(c)} As Variant" for c in params)
    kind = "Function" if returns_rs else "Sub"
    lines = [f"Public {kind} {name}({args})" + (" As ADODB.Recordset" if returns_rs else ""),
             "    Dim cnn As ADODB.Connection", "    Dim cmd As ADODB.Command"]
    if returns_rs:
        lines.append("    Dim rs As ADODB.Recordset")
    lines += ["", "    On Error GoTo CleanFail", "    Set cnn = OpenConnection()",
              "    Set cmd = New ADODB.Command", "    Set cmd.ActiveConnection = cnn",
              "    cmd.CommandType = adCmdText"]
    lines += vba_sql_assign("cmd.CommandText", sql)
    for c in params:
        ado, size = vba_type_for(c)
        lines.append(f"    AddParam cmd, {ado}, {size}, {_vba_arg(c)}")
    if returns_rs:
        lines += ["    Set rs = cmd.Execute", "    Set rs.ActiveConnection = Nothing", f"    Set {name} = rs"]
    else:
        lines.append("    cmd.Execute")
    lines += ["", "CleanExit:", "    Set cmd = Nothing", "    CloseConnection cnn", f"    Exit {kind}", "",
              "CleanFail:",
              f'    MsgBox "{name} failed. Error " & CStr(Err.Number) & ": " & Err.Description, vbCritical, "Database"',
              "    Resume CleanExit", f"End {kind}", ""]
    return lines


def build_vba_crud_module(profile: dict, table: str, columns: list[dict]) -> str:
    stmts = build_crud(table, columns, named=False)
    base = safe_ident(table)
    key = pick_key(columns)
    lines = [
        "Option Explicit",
        "",
        "' Generated from uploaded documentation. Review before use.",
        "' Requires: Tools > References > Microsoft ActiveX Data Objects 6.1 Library",
        f'Private Const CONN_STR As String = "{escape_vba_literal(build_connection_string(profile, "ado"))}"',
        "",
        "Private Function OpenConnection() As ADODB.Connection",
        "    Dim cnn As ADODB.Connection",
        "    Set cnn = New ADODB.Connection",
        "    cnn.CursorLocation = adUseClient",
        "    cnn.ConnectionTimeout = 30",
        "    cnn.CommandTimeout = 60",
        "    cnn.Open CONN_STR",
        "    Set OpenConnection = cnn",
        "End Function",
        "",
        "Private Sub CloseConnection(ByRef cnn As ADODB.Connection)",
        "    If Not cnn Is Nothing Then",
        "        If cnn.State = adStateOpen Then cnn.Close",
        "        Set cnn = Nothing",
        "    End If",
        "End Sub",
        "",
        "Private Sub AddParam(ByVal cmd As ADODB.Command, ByVal paramType As Long, ByVal size As Long, ByVal value As Variant)",
        "    cmd.Parameters.Append cmd.CreateParameter(vbNullString, paramType, adParamInput, size, value)",
        "End Sub",
        "",
    ]
    if "select_all" in stmts:
        lines += _vba_proc(f"Get{base}All", *stmts["select_all"], returns_rs=True)
    if "select_by_key" in stmts and key:
        lines += _vba_proc(f"Get{base}By{pascal(key['name'])}", *stmts["select_by_key"], returns_rs=True)
    if "insert" in stmts:
        lines += _vba_proc(f"Insert{base}", *stmts["insert"], returns_rs=False)
    if "update" in stmts and key:
        lines += _vba_proc(f"Update{base}", *stmts["update"], returns_rs=False)
    if "delete" in stmts and key:
        lines += _vba_proc(f"Delete{base}", *stmts["delete"], returns_rs=False)
    return "\n".join(lines)


def build_python_module(profile: dict, table: str, columns: list[dict]) -> str:
    stmts = build_crud(table, columns, named=False)
    key = pick_key(columns)
    lines = [
        '"""Data access module generated from uploaded documentation. Review before use.',
        "",
        "Requires: pip install pyodbc",
        "SQL authentication: set DB_PASSWORD in the environment; never hard-code it.",
        '"""',
        "import os",
        "",
        "import pyodbc",
        "",
        f"CONN_STR = {build_connection_string(profile, 'odbc')!r}",
        "",
        "",
        "def get_connection() -> pyodbc.Connection:",
        '    password = os.environ.get("DB_PASSWORD", "")',
        '    return pyodbc.connect(CONN_STR.replace("YOUR_PASSWORD", password), timeout=30)',
        "",
        "",
        "def fetch_rows(sql: str, params: tuple = ()) -> list[dict]:",
        "    conn = get_connection()",
        "    try:",
        "        cur = conn.cursor()",
        "        cur.execute(sql, params)",
        "        cols = [d[0] for d in cur.description]",
        "        return [dict(zip(cols, row)) for row in cur.fetchall()]",
        "    finally:",
        "        conn.close()",
        "",
        "",
        "def execute_write(sql: str, params: tuple) -> int:",
        "    conn = get_connection()",
        "    try:",
        "        cur = conn.cursor()",
        "        cur.execute(sql, params)",
        "        conn.commit()",
        "        return cur.rowcount",
        "    except Exception:",
        "        conn.rollback()",
        "        raise",
        "    finally:",
        "        conn.close()",
        "",
    ]
    for name, (sql, _) in stmts.items():
        lines.append(f"SQL_{name.upper()} = {sql!r}")
    lines.append("")

    def tup(names: list[str]) -> str:
        return "(" + ", ".join(names) + ("," if len(names) == 1 else "") + ")"

    if "select_all" in stmts:
        lines += ["", "def select_all() -> list[dict]:", "    return fetch_rows(SQL_SELECT_ALL)"]
    if "select_by_key" in stmts and key:
        k = snake(key["name"])
        lines += ["", f"def get_by_key({k}) -> dict | None:",
                  f"    rows = fetch_rows(SQL_SELECT_BY_KEY, {tup([k])})", "    return rows[0] if rows else None"]
    if "insert" in stmts:
        args = [snake(c["name"]) for c in stmts["insert"][1]]
        lines += ["", f"def insert_row({', '.join(args)}) -> int:",
                  f"    return execute_write(SQL_INSERT, {tup(args)})"]
    if "update" in stmts and key:
        params = [snake(c["name"]) for c in stmts["update"][1]]
        lines += ["", f"def update_row({', '.join(params)}) -> int:",
                  f"    return execute_write(SQL_UPDATE, {tup(params)})"]
    if "delete" in stmts and key:
        k = snake(key["name"])
        lines += ["", f"def delete_row({k}) -> int:", f"    return execute_write(SQL_DELETE, {tup([k])})"]
    return "\n".join(lines) + "\n"


def build_sql_script(profile: dict, table: str, columns: list[dict]) -> str:
    stmts = build_crud(table, columns, named=True)
    tbl = qualify(table)
    labels = {"select_all": "Read the first 100 rows", "select_by_key": "Read one row by key",
              "insert": "Insert a row", "update": "Update a row by key", "delete": "Delete a row by key"}
    lines = [f"-- Generated from uploaded documentation for {tbl}.",
             "-- Bind @parameters from the application; never build these statements by string concatenation.",
             ""]
    for name, (sql, _) in stmts.items():
        lines += [f"-- {labels[name]}", sql, ""]
    lines += ["-- Sample queries", f"SELECT COUNT(*) AS RowCount FROM {tbl};"]
    for c in columns:
        if c["nullable"] and not c["pk"]:
            lines.append(f"SELECT COUNT(*) AS MissingValues FROM {tbl} WHERE [{c['name']}] IS NULL;")
            break
    for c in columns:
        if parse_sql_type(c["type"])[0] in ("date", "datetime", "datetime2", "smalldatetime"):
            lines.append(f"SELECT * FROM {tbl} WHERE [{c['name']}] >= DATEADD(DAY, -30, SYSDATETIME());")
            break
    lines += ["", "-- Multi-step write pattern", "BEGIN TRY",
              "    BEGIN TRANSACTION;",
              "    -- Run related INSERT / UPDATE / DELETE statements here.",
              "    COMMIT TRANSACTION;", "END TRY", "BEGIN CATCH",
              "    IF @@TRANCOUNT > 0 ROLLBACK TRANSACTION;",
              "    THROW;", "END CATCH;", ""]
    return "\n".join(lines)


def build_rest_client(profile: dict) -> str:
    endpoints = profile["endpoints"]
    if not endpoints:
        return "# No REST endpoints were found in the documentation."
    base = "YOUR_BASE_URL"
    if profile["base_urls"]:
        m = re.match(r"https?://[^/]+", profile["base_urls"][0])
        base = m.group(0) if m else base
    auth = profile["auth_methods"]
    if any("API key" in a for a in auth):
        header_lines = ["def _headers() -> dict:",
                        '    return {"Accept": "application/json", "X-API-Key": os.environ["API_KEY"]}']
    elif any("OAuth" in a for a in auth):
        header_lines = ["def _headers() -> dict:", '    token = os.environ["API_TOKEN"]',
                        '    return {"Accept": "application/json", "Authorization": "Bearer " + token}']
    else:
        header_lines = ["def _headers() -> dict:",
                        '    # TODO: authentication was not documented; add the required header here.',
                        '    return {"Accept": "application/json"}']
    lines = ['"""REST client generated from uploaded API documentation. Review before use.',
             "",
             "Requires: pip install requests",
             '"""', "import os", "", "import requests", "", f"BASE_URL = {base!r}", ""] + header_lines
    seen = set()
    for method, path in endpoints:
        fname = re.sub(r"[^A-Za-z0-9]+", "_", f"{method}_{path}").strip("_").lower()
        if fname in seen:
            continue
        seen.add(fname)
        params = [snake(p) for p in re.findall(r"\{(\w+)\}", path)]
        path_expr = re.sub(r"\{(\w+)\}", lambda m: "{" + snake(m.group(1)) + "}", path)
        has_body = method in ("POST", "PUT", "PATCH")
        args = params + (["payload: dict | None = None"] if has_body else [])
        kwargs = "json=payload, " if has_body else ""
        lines += ["", "",
                  f"def {fname}({', '.join(args)}) -> object:",
                  f'    url = f"{{BASE_URL}}{path_expr}"',
                  f"    response = requests.{method.lower()}(url, headers=_headers(), {kwargs}timeout=30)",
                  "    response.raise_for_status()",
                  "    return response.json() if response.content else None"]
    return "\n".join(lines) + "\n"


def build_connection_examples(profile: dict) -> str:
    lines = [
        "' ADO / OLE DB (VBA, requires ADODB reference)",
        f'Const CONN_STR = "{build_connection_string(profile, "ado")}"',
        "",
        "' ODBC, DSN-less (VBA, Python pyodbc, ADO.NET)",
        f'"{build_connection_string(profile, "odbc")}"',
    ]
    if any(re.search(r"(?i)\bdsn\s*=", c) for c in profile["connection_strings"]):
        lines += ["", "' DSN-based (requires a configured DSN on each workstation)",
                  '"DSN=YOUR_DSN;UID=YOUR_USER;PWD=YOUR_PASSWORD;"']
    lines += ["", "' Credentials: replace YOUR_USER / YOUR_PASSWORD from a secure store or environment variable."]
    return "\n".join(lines)


def generate_artifact(profile: dict, target: str, table: str, columns: list[dict]) -> dict:
    base = safe_ident(table)
    if target == "VBA (ADO)":
        return {"title": f"VBA ADO data module for {table}", "language": "vb", "filename": f"{base}_Data.bas",
                "code": build_vba_crud_module(profile, table, columns),
                "notes": ["Add the reference Microsoft ActiveX Data Objects 6.1 Library before importing.",
                          "Variable-length columns without a documented size default to 255 characters.",
                          "Replace YOUR_USER / YOUR_PASSWORD with a credential lookup; do not store it in the module."]}
    if target == "T-SQL scripts":
        return {"title": f"T-SQL CRUD scripts for {table}", "language": "sql", "filename": f"{base}_crud.sql",
                "code": build_sql_script(profile, table, columns),
                "notes": ["Statements use @parameters; bind them through ADO or pyodbc parameters."]}
    if target == "Python (pyodbc)":
        return {"title": f"Python pyodbc data module for {table}", "language": "python",
                "filename": f"{base}_data.py", "code": build_python_module(profile, table, columns),
                "notes": ["Set DB_PASSWORD in the environment for SQL authentication.",
                          "Requires pip install pyodbc and the ODBC driver named in the connection string."]}
    if target == "Python (REST API)":
        return {"title": "Python REST client", "language": "python", "filename": "api_client.py",
                "code": build_rest_client(profile),
                "notes": ["Set API_KEY or API_TOKEN in the environment when the API requires it.",
                          "Endpoints come from the documentation; path parameters become function arguments."]}
    return {"title": "Connection examples", "language": "text", "filename": "connection_examples.txt",
            "code": build_connection_examples(profile), "notes": ["Choose the flavour that matches your driver."]}


# ----- validation -----------------------------------------------------------

def validate_code(code: str, profile: dict) -> list[dict]:
    results: list[dict] = []
    schema = profile.get("schema", {})
    known_tables = {normalize_ident(t): t for t in schema}
    known_cols = {c["name"].lower() for cols in schema.values() for c in cols}
    lower = code.lower()

    def add(status: str, message: str) -> None:
        results.append({"status": status, "message": message})

    # Ignore comment lines so prose like "Update the record" is not read as SQL.
    clean = "\n".join(l for l in code.splitlines() if not re.match(r"^\s*('|--|#|//)", l))

    if not schema:
        add("WARN", "No documented schema is available, so table and column names were not verified.")
    else:
        # Only SQL statements are checked: whole SQL files, or SQL string literals inside VBA/Python.
        sql_stmt = re.compile(r"(?is)\b(SELECT\s.+?\sFROM|INSERT\s+INTO|UPDATE\s+\S+\s+SET|DELETE\s+FROM)\b")
        if sql_stmt.search(clean) and not re.search(r"(?i)\b(Dim|Sub|Function|ADODB|Public|Private|def|import)\b", code):
            chunks = [clean]
        else:
            joined = re.sub(r'"\s*&\s*_\s*\n\s*"', "", clean)  # VBA line continuations
            literals = [m.replace('""', '"') for m in re.findall(r'"((?:[^"\n]|"")*)"', joined)]
            literals += re.findall(r"'([^'\n]*)'", joined)
            chunks = [lit for lit in literals if sql_stmt.search(lit)]
        refs: list[str] = []
        for chunk in chunks:
            refs += re.findall(
                r"(?i)\b(?:FROM|JOIN|INTO|UPDATE)\s+((?:\[[^\]]+\]|\w+)(?:\s*\.\s*(?:\[[^\]]+\]|\w+))*)", chunk)
        for ref in dict.fromkeys(normalize_ident(r) for r in refs):
            if not ref or ref in STOP_WORDS:
                continue
            if ref in known_tables:
                add("PASS", f"Table '{known_tables[ref]}' is in the documentation.")
            else:
                add("FAIL", f"Table '{ref}' is referenced but not in the documentation.")

        def column_token(tok: str) -> str | None:
            tok = tok.strip()
            if not tok or tok == "*" or "(" in tok:
                return None
            tok = re.split(r"(?i)\s+AS\s+|\s+", tok)[0].split(".")[-1].strip("[]`\" ")
            if not re.fullmatch(r"\w+", tok) or tok.upper() in SQL_KEYWORDS or tok.isdigit():
                return None
            return tok

        candidates: list[str] = []
        for chunk in chunks:
            for sel in re.findall(r"(?is)\bSELECT\s+(.*?)\s+FROM\b", chunk):
                candidates += [t for t in (column_token(x) for x in sel.split(",")) if t]
            for ins in re.findall(r"(?is)INSERT\s+INTO\s+\S+\s*\((.*?)\)\s*VALUES", chunk):
                candidates += [t for t in (column_token(x) for x in ins.split(",")) if t]
            for sets in re.findall(r"(?is)\bSET\s+(.*?)\s+WHERE\b", chunk):
                for part in sets.split(","):
                    t = column_token(part.split("=")[0])
                    if t:
                        candidates.append(t)
            for w in re.findall(r"(?i)\bWHERE\s+(\[?\w+\]?)\s*(?:=|<|>|<>|\bLIKE\b|\bIN\b|\bIS\b)", chunk):
                t = column_token(w)
                if t:
                    candidates.append(t)
        bad = sorted({t for t in candidates if known_cols and t.lower() not in known_cols})
        for name in bad:
            add("FAIL", f"Column '{name}' is not in the documented schema.")
        if candidates and not bad:
            add("PASS", "All referenced columns exist in the documentation.")

    if re.search(r"trustservercertificate\s*=\s*(true|yes)", lower):
        add("FAIL", "TrustServerCertificate is enabled; certificate validation is disabled.")
    if re.search(r"encrypt\s*=\s*(no|false)", lower):
        add("FAIL", "Encryption is disabled in the connection string.")
    if re.search(r"(?:pwd|password)\s*=\s*(?!your_|<|\{|\?|\$|os\.|%)[^;\"\s&]{3,}", lower):
        add("FAIL", "A hard-coded password literal was found; load it from a secure store instead.")
    if "sqloledb" in lower or "sqlncli" in lower:
        add("WARN", "Deprecated provider (SQLOLEDB or SQLNCLI); use MSOLEDBSQL or ODBC Driver 18.")
    doc_auth = profile.get("auth_methods", [])
    doc_windows = any("Windows" in a for a in doc_auth)
    doc_sql_only = doc_auth and not doc_windows and any("SQL" in a for a in doc_auth)
    if doc_sql_only and ("trusted_connection=yes" in lower or "integrated security=sspi" in lower):
        add("WARN", "Code uses Windows authentication, but the documentation lists SQL login only.")
    if ("provider=" in lower or "driver=" in lower) and "encrypt=" not in lower:
        add("WARN", "Connection string does not set Encrypt.")
    doc_ports = profile.get("ports", [])
    code_ports = [a or b for a, b in re.findall(r"server\s*=\s*[^;\"]*,\s*(\d{4,5})|port\s*=\s*(\d{2,5})", lower)]
    for port in code_ports:
        if doc_ports and port not in doc_ports:
            add("WARN", f"Port {port} is not one of the documented ports ({', '.join(doc_ports)}).")
    if re.search(r"(?i)(sql|commandtext|query)\s*=\s*\"[^\"]*\"\s*&", clean) or \
            re.search(r"(?i)\b(select|insert|update|delete)\b[^\"\n]*\"\s*(\+|&)", clean):
        add("WARN", "SQL appears to be built by string concatenation; use parameters instead.")
    if "on error resume next" in lower:
        add("WARN", "On Error Resume Next can hide database failures.")
    if not any(r["status"] in ("FAIL", "WARN") for r in results):
        add("PASS", "No conflicts with the documented connection, authentication, or schema rules.")
    return results


# ----- reporting ------------------------------------------------------------

def _md_table(headers: list[str], rows: list[list]) -> list[str]:
    def esc(v) -> str:
        return str(v).replace("|", "\\|").replace("\n", " ")
    out = ["| " + " | ".join(headers) + " |", "|" + "---|" * len(headers)]
    out += ["| " + " | ".join(esc(v) for v in row) + " |" for row in rows]
    return out


def build_report(profile: dict, validation: list[dict] | None, artifact: dict | None) -> str:
    total_cols = sum(len(c) for c in profile["schema"].values())
    lines = [
        f"# Implementation Report: {', '.join(profile['sources']) or 'documentation'}",
        "",
        f"_Generated {datetime.now().strftime('%Y-%m-%d %H:%M')}_",
        "",
        "## Summary",
        f"- Database engine: {profile['engine']}",
        f"- Documentation score: {profile['score']}/100",
        f"- Tables: {len(profile['schema'])}, columns: {total_cols}",
        f"- Authentication: {', '.join(profile['auth_methods']) or 'Not documented'}",
        f"- Protocols: {', '.join(profile['protocols']) or 'Not documented'}",
        f"- Providers / drivers: {', '.join(profile['providers']) or 'Not documented'}",
        f"- Ports: {', '.join(profile['ports']) or 'Not documented'}",
        "",
        "## Connection",
    ]
    lines += ["```ini", *(profile["connection_strings"] or ["# No connection string documented"]), "```", ""]
    lines += ["## Implementation steps"] + [f"{i}. {s}" for i, s in enumerate(profile["steps"], 1)] + [""]
    lines += ["## Schema"]
    if profile["schema"]:
        for table, cols in profile["schema"].items():
            lines += [f"### {table}", ""]
            lines += _md_table(["Column", "Type", "Nullable", "Primary key"],
                               [[c["name"], c["type"], "Yes" if c["nullable"] else "No", "Yes" if c["pk"] else ""]
                                for c in cols]) + [""]
    else:
        lines += ["No schema was extracted from the documentation.", ""]
    if profile["endpoints"]:
        lines += ["## REST endpoints"]
        lines += _md_table(["Method", "Path"], profile["endpoints"]) + [""]
    lines += ["## Integration issues"]
    if profile["issues"]:
        lines += _md_table(["Severity", "Issue", "Recommendation"],
                           [[i["severity"], i["title"], i["recommendation"]] for i in profile["issues"]]) + [""]
    else:
        lines += ["No integration issues were detected.", ""]
    if validation:
        lines += ["## Validation results"]
        lines += _md_table(["Status", "Finding"], [[r["status"], r["message"]] for r in validation]) + [""]
    if artifact and artifact.get("code"):
        lines += [f"## Generated artifact: {artifact['title']}", "",
                  f"```{artifact['language']}", artifact["code"], "```", ""]
    lines += ["---", "_Generated by VBA Database Expert. Verify all code in a non-production environment._"]
    return "\n".join(lines)


with st.sidebar:
    st.markdown("## VBA Database Expert")
    st.caption("Excel automation & database diagnostics")
    page = st.radio(
        "Navigation",
        ["Dashboard", "VBA Analyzer", "SQL Analyzer", "ODBC Troubleshooter",
         "Database Communication", "Excel VBA Generator", "Documentation Studio",
         "Learning Center", "Reports"],
        label_visibility="collapsed",
    )
    st.markdown("---")
    st.caption("Workspace")
    st.success("Analysis engine ready")
    st.caption("Data is processed locally in this session.")


st.markdown(
    '<div class="hero"><h1>VBA Database Expert</h1>'
    '<p>Analyze, optimize, secure, and document Excel-to-database solutions.</p></div>',
    unsafe_allow_html=True,
)


if page == "Dashboard":
    history = st.session_state.history
    c1, c2, c3, c4 = st.columns(4)
    c1.metric("Analyses", len(history))
    c2.metric("Database Status", "Ready")
    c3.metric("Security Checks", sum(1 for h in history if h["kind"] in ("VBA", "ODBC", "Database")))
    c4.metric("Average Score", f"{round(sum(h['score'] for h in history) / len(history)) if history else 100}/100")

    left, right = st.columns([1.45, 1])
    with left:
        st.subheader("Recent analyses")
        if history:
            df = pd.DataFrame(history)
            st.dataframe(df, width="stretch", hide_index=True)
        else:
            st.info("No analyses yet. Run a VBA, SQL, ODBC, or communication review.")
    with right:
        st.subheader("Analysis mix")
        if history:
            counts = pd.DataFrame(history)["kind"].value_counts().rename_axis("kind").reset_index(name="count")
            fig = px.pie(counts, names="kind", values="count", hole=.58,
                         color_discrete_sequence=["#2563eb", "#38bdf8", "#14b8a6", "#f59e0b"])
            fig.update_layout(margin=dict(l=10, r=10, t=10, b=10), legend_title_text="")
            st.plotly_chart(fig, width="stretch")
        else:
            st.markdown('<div class="success-card">Dashboard ready for your first analysis.</div>',
                        unsafe_allow_html=True)


elif page == "VBA Analyzer":
    st.subheader("VBA Code Analyzer")
    uploaded = st.file_uploader("Upload .bas, .txt, or .vb file", type=["bas", "txt", "vb"],
                                help="Maximum 1 MB")
    code = ""
    if uploaded:
        if uploaded.size > 1024 * 1024:
            st.error("Upload exceeds the 1 MB limit.")
        else:
            code = decode_upload(uploaded.getvalue())
    code = code_editor("Paste VBA code", "vba_code") or code

    if st.button("Analyze VBA", type="primary"):
        with st.spinner("Analyzing VBA structure and database patterns..."):
            report = analyze_vba(code)
        add_history("VBA", "VBA code review", report["score"], report["issues"])
        render_report(report, "VBA Code Analysis Report")


elif page == "SQL Analyzer":
    st.subheader("SQL Query Analyzer")
    sql = st.text_area("Paste SQL query", height=300, key="sql_code",
                       placeholder="SELECT * FROM dbo.Orders\nWHERE CustomerId = @CustomerId")
    uploaded = st.file_uploader("Upload SQL file", type=["sql", "txt"], help="Maximum 1 MB")
    if uploaded:
        if uploaded.size > 1024 * 1024:
            st.error("Upload exceeds the 1 MB limit.")
        else:
            sql = decode_upload(uploaded.getvalue())

    if st.button("Analyze SQL", type="primary"):
        with st.spinner("Analyzing query structure..."):
            report = analyze_sql(sql)
        add_history("SQL", "SQL query review", report["score"], report["issues"])
        render_report(report, "SQL Analysis Report")
        st.subheader("Query Logic")
        st.write(report["logic"])


elif page == "ODBC Troubleshooter":
    st.subheader("ODBC Connection Troubleshooter")
    connection = st.text_area(
        "Paste ODBC/AOLEDB connection string",
        height=180,
        key="odbc_string",
        placeholder="Server=myserver;Database=mydb;Trusted_Connection=yes;Encrypt=yes;",
    )
    if connection:
        st.caption("Redacted preview")
        st.code(masked(connection), language="ini")

    error_text = st.text_area("Paste connection or driver error (optional)", height=120,
                              key="odbc_error")
    if st.button("Diagnose Connection", type="primary"):
        report = analyze_odbc(connection)
        if error_text:
            lower_error = error_text.lower()
            if "architecture mismatch" in lower_error or "driver 32" in lower_error:
                report["issues"].append("Error suggests a 32-bit/64-bit driver architecture mismatch.")
                report["fixes"].append("Match the Office process architecture and ODBC driver architecture.")
                report["score"] = max(0, report["score"] - 15)
            if "server was not found" in lower_error or "network-related" in lower_error:
                report["issues"].append("Error suggests DNS, network, firewall, or server-name resolution failure.")
                report["fixes"].append("Test name resolution, TCP connectivity, firewall policy, and SQL Server reachability.")
                report["score"] = max(0, report["score"] - 12)
            if "login failed" in lower_error or "authentication" in lower_error:
                report["issues"].append("Error suggests authentication or account-permission failure.")
                report["fixes"].append("Verify the login, database user mapping, and least-privilege permissions.")
                report["score"] = max(0, report["score"] - 10)
        add_history("ODBC", "ODBC connection diagnosis", report["score"], report["issues"])
        render_report(report, "ODBC Troubleshooting Report")


elif page == "Database Communication":
    st.subheader("VBA-to-Database Communication Reviewer")
    communication_code = st.text_area(
        "Paste VBA database/ADO/DAO code",
        height=360,
        key="communication_code",
        placeholder="Dim cnn As ADODB.Connection\nSet cnn = New ADODB.Connection",
    )
    col1, col2 = st.columns(2)
    with col1:
        uses_transactions = st.checkbox("Code uses transactions")
        uses_parameterized = st.checkbox("Code uses parameterized queries")
    with col2:
        closes_connections = st.checkbox("Code closes and destroys objects")
        uses_trusted_auth = st.checkbox("Code uses trusted authentication")

    if st.button("Review Communication", type="primary"):
        report = analyze_vba(communication_code)
        if not uses_transactions:
            report["issues"].append("Explicit transaction handling was not confirmed.")
            report["fixes"].append("Use BeginTrans/CommitTrans/RollbackTrans for multi-step writes.")
            report["score"] -= 8
        if not uses_parameterized:
            report["issues"].append("Parameterized query usage was not confirmed.")
            report["fixes"].append("Use Command parameters instead of concatenated user input.")
            report["score"] -= 12
        if not closes_connections:
            report["issues"].append("Connection and recordset cleanup was not confirmed.")
            report["fixes"].append("Close Recordset and Connection objects, then set references to Nothing.")
            report["score"] -= 10
        if not uses_trusted_auth:
            report["issues"].append("Trusted authentication was not confirmed.")
            report["fixes"].append("Prefer Windows authentication or a managed secret provider.")
            report["score"] -= 5
        report["score"] = max(0, report["score"])
        add_history("Database", "VBA database communication review", report["score"], report["issues"])
        render_report(report, "Database Communication Review")


elif page == "Excel VBA Generator":
    st.subheader("Excel VBA Generator")

    uploaded = st.file_uploader(
        "Upload workbook",
        type=["xlsx", "xlsm"],
        help="Maximum 25 MB",
        key="generator_workbook",
    )
    if not uploaded:
        st.session_state.generator_profile = None  # clear stale workbook profile after removal
    if uploaded:
        if uploaded.size > 25 * 1024 * 1024:
            st.session_state.generator_profile = None
            st.error("Upload exceeds the 25 MB limit.")
        else:
            try:
                profile = analyze_workbook(uploaded)
                st.session_state.generator_profile = profile
                c1, c2, c3, c4 = st.columns(4)
                c1.metric("Workbook", profile["filename"][:24])
                c2.metric("Sheets", profile["sheet_count"])
                c3.metric("Tables", sum(len(sheet["tables"]) for sheet in profile["sheets"]))
                c4.metric("Named Ranges", len(profile["defined_names"]))

                workbook_rows = []
                for sheet in profile["sheets"]:
                    workbook_rows.append({
                        "Worksheet": sheet["name"],
                        "Used Range": sheet["used_range"],
                        "Max Row": sheet["max_row"],
                        "Max Column": sheet["max_column"],
                        "Formula Cells": sheet["formula_count"],
                        "Tables": ", ".join(table["name"] for table in sheet["tables"]) or "-",
                        "Visible": sheet["visible"],
                    })
                st.dataframe(pd.DataFrame(workbook_rows), width="stretch", hide_index=True)

                with st.expander("Workbook tables and named ranges"):
                    table_rows = [
                        {"Worksheet": sheet["name"], "Table": table["name"],
                         "Range": table["range"], "Columns": ", ".join(table["columns"])}
                        for sheet in profile["sheets"]
                        for table in sheet["tables"]
                    ]
                    st.dataframe(pd.DataFrame(table_rows), width="stretch", hide_index=True) if table_rows else st.write("No Excel tables detected.")
                    if profile["defined_names"]:
                        st.write("Named ranges:")
                        st.code("\n".join(
                            f'{item["name"]} = {item["reference"]}'
                            for item in profile["defined_names"]
                        ), language="text")
            except Exception as exc:
                st.error(f"Could not analyze workbook: {exc}")

    st.markdown("### Automation requirements")
    requirements = st.text_area(
        "Describe what the VBA macro should do",
        height=180,
        key="generator_requirements",
        placeholder="Copy used data from Sales to Summary, format the header row, add totals, and save a PDF.",
    )

    if st.button("Generate VBA", type="primary", disabled=not requirements.strip()):
        generated = generate_vba(st.session_state.generator_profile, requirements)
        st.session_state.generated_vba = generated["code"]
        st.session_state.generator_explanation = generated["explanation"]
        st.session_state.generator_recommendations = generated["recommendations"]
        st.session_state.generator_warnings = generated["warnings"]
        add_history("VBA", "Excel VBA generator", 90 if generated["code"] else 0,
                    generated["warnings"])

    if st.session_state.generated_vba:
        st.markdown("### Generated module")
        st.code(st.session_state.generated_vba, language="vb")
        st.download_button(
            "Download .bas Module",
            data=st.session_state.generated_vba.encode("utf-8"),
            file_name="GeneratedAutomation.bas",
            mime="text/plain",
        )

        tab_code, tab_explain, tab_debug = st.tabs(["Step-by-step Explanation", "Compatibility", "Refine"])
        with tab_code:
            for step in st.session_state.generator_explanation:
                st.markdown(f"- {html.escape(step)}")
            st.markdown("#### Performance and best practices")
            for recommendation in st.session_state.generator_recommendations:
                st.markdown(f"- {html.escape(recommendation)}")
        with tab_explain:
            for warning in st.session_state.generator_warnings:
                cls = "warning-card" if "No critical" not in warning else "success-card"
                st.markdown(f'<div class="{cls}">{html.escape(warning)}</div>', unsafe_allow_html=True)
            st.markdown("The module is designed for the uploaded workbook's detected first two worksheets. "
                        "Change sheet references or table names if your automation targets a different range.")
        with tab_debug:
            refinement = st.text_area(
                "Refinement prompt",
                height=130,
                key="generator_refinement",
                placeholder="Add a final-row check, only process rows marked Complete, and export to PDF.",
            )
            if st.button("Apply Refinement"):
                generated = generate_vba(
                    st.session_state.generator_profile,
                    st.session_state.generator_requirements,
                    refinement,
                )
                st.session_state.generated_vba = generated["code"]
                st.session_state.generator_explanation = generated["explanation"]
                st.session_state.generator_recommendations = generated["recommendations"]
                st.session_state.generator_warnings = generated["warnings"]
                st.rerun()


elif page == "Learning Center":
    st.subheader("Learning Center")
    tab1, tab2, tab3 = st.tabs(["Tutorials", "Best Practices", "Sample Projects"])
    with tab1:
        st.markdown("### ADO connection workflow")
        st.code("""Public Sub Example()
    Dim cnn As ADODB.Connection
    Dim cmd As ADODB.Command
    On Error GoTo CleanFail

    Set cnn = New ADODB.Connection
    cnn.Open "Provider=SQLOLEDB;Server=YOUR_SERVER;Database=YOUR_DB;Trusted_Connection=yes;"

    Set cmd = New ADODB.Command
    Set cmd.ActiveConnection = cnn
    cmd.CommandText = "dbo.usp_GetOrders"
    cmd.CommandType = adCmdStoredProc
    cmd.Parameters.Append cmd.CreateParameter("@CustomerId", adInteger, adParamInput, , 123)
    cmd.Execute
CleanExit:
    If Not cnn Is Nothing Then
        If cnn.State = adStateOpen Then cnn.Close
    End If
    Set cmd = Nothing
    Set cnn = Nothing
    Exit Sub
CleanFail:
    MsgBox "Database error " & Err.Number & ": " & Err.Description, vbCritical
    Resume CleanExit
End Sub""", language="vb")
    with tab2:
        st.markdown("""
- Use `Option Explicit` and explicit object types.
- Use ADO parameters or stored procedures.
- Close and release connection and recordset objects.
- Use arrays and `CopyFromRecordset` instead of cell-by-cell loops.
- Prefer Windows authentication and secure secret stores.
- Use transactions for related writes.
- Mask passwords and never commit credentials to source control.
""")
    with tab3:
        st.markdown("""
### Recommended practice projects
1. Parameterized SQL Server reporting workbook
2. Stored-procedure result viewer
3. ODBC configuration diagnostic tool
4. Bulk Excel import with staging and validation
5. VBA database code quality dashboard
""")
        st.selectbox("Recommended next quiz", [
            "ADO object lifecycle",
            "SQL joins and cardinality",
            "VBA error handling",
            "ODBC driver architecture",
        ])


elif page == "Reports":
    st.subheader("Report Center")
    if not st.session_state.history:
        st.info("No completed analyses are available for export.")
    else:
        df = pd.DataFrame(st.session_state.history)
        st.dataframe(df, width="stretch", hide_index=True)
        csv = df.to_csv(index=False).encode("utf-8")
        st.download_button("Export Analysis History as CSV", data=csv,
                           file_name="vba_database_expert_history.csv", mime="text/csv")


elif page == "Documentation Studio":
    st.subheader("Documentation Studio")
    st.caption("Upload database documentation to extract connection rules and schema, generate matching code, "
               "and validate it. Analysis runs locally in this session.")
    profile = st.session_state.doc_profile
    tab_upload, tab_analysis, tab_generate, tab_validate, tab_report = st.tabs(
        ["1 · Upload", "2 · Analysis", "3 · Generate", "4 · Validate", "5 · Issues & Report"])

    with tab_upload:
        docs = st.file_uploader(
            "Upload documentation",
            type=["pdf", "docx", "md", "txt", "sql", "csv", "html", "htm"],
            accept_multiple_files=True,
            help="Database docs, technical manuals, API references, data dictionaries, connection guides. "
                 "25 MB per file. PDF needs pypdf and DOCX needs python-docx.",
            key="doc_files",
        )
        pasted = st.text_area(
            "Or paste documentation text", height=160, key="doc_paste",
            placeholder="Server=SQLPROD01;Database=Sales;Trusted_Connection=yes;Encrypt=yes;\n"
                        "CREATE TABLE dbo.Orders (OrderId INT PRIMARY KEY, CustomerId INT NOT NULL);",
        )
        if st.button("Analyze documentation", type="primary", disabled=not (docs or pasted.strip())):
            parts, sources = [], []
            for f in docs or []:
                if f.size > MAX_DOC_BYTES:
                    st.error(f"{f.name}: exceeds the 25 MB limit.")
                    continue
                try:
                    parts.append(extract_document_text(f.name, f.getvalue()))
                    sources.append(f.name)
                except Exception as exc:
                    st.error(f"{f.name}: {exc}")
            if pasted.strip():
                parts.append(pasted)
                sources.append("pasted text")
            combined = "\n\n".join(parts)
            if not combined.strip():
                st.warning("No readable text was extracted. Scanned PDFs need OCR before they can be analyzed.")
            else:
                with st.spinner("Parsing connection rules, schema, and integration risks..."):
                    st.session_state.doc_profile = analyze_documentation(combined, sources)
                st.session_state.doc_code = None
                st.session_state.doc_validation = None
                profile = st.session_state.doc_profile
                add_history("Docs", f"Documentation: {', '.join(sources)}", profile["score"], profile["issues"])
                st.success(f"Analyzed {len(sources)} source(s): {len(profile['schema'])} table(s) found. "
                           "Continue with the Analysis tab.")

    if not profile:
        for tab in (tab_analysis, tab_generate, tab_validate, tab_report):
            with tab:
                st.info("Upload or paste documentation in step 1 to continue.")
    else:
        with tab_analysis:
            total_cols = sum(len(c) for c in profile["schema"].values())
            m1, m2, m3, m4 = st.columns(4)
            m1.metric("Tables", len(profile["schema"]))
            m2.metric("Columns", total_cols)
            m3.metric("Auth methods", len(profile["auth_methods"]))
            m4.metric("Engine", profile["engine"])

            left, right = st.columns(2)
            with left:
                st.markdown("#### Connection requirements")
                if profile["connection_strings"]:
                    st.code("\n".join(profile["connection_strings"]), language="ini")
                else:
                    st.caption("No connection string found in the documentation.")
                st.markdown("**Authentication**")
                st.markdown("".join(f'<span class="pill">{html.escape(a)}</span>' for a in profile["auth_methods"])
                            or "Not documented", unsafe_allow_html=True)
                st.markdown("**Protocols**")
                st.markdown("".join(f'<span class="pill">{html.escape(p)}</span>' for p in profile["protocols"])
                            or "Not documented", unsafe_allow_html=True)
                st.markdown("**Providers / drivers:** " + (", ".join(profile["providers"]) or "Not documented"))
                st.markdown("**Ports:** " + (", ".join(profile["ports"]) or "Not documented"))
            with right:
                st.markdown("#### Implementation process")
                for i, step in enumerate(profile["steps"], 1):
                    st.markdown(f"{i}. {step}")

            st.markdown("#### Schema")
            if profile["schema"]:
                for table, cols in profile["schema"].items():
                    with st.expander(f"{table} ({len(cols)} columns)"):
                        st.dataframe(pd.DataFrame(cols), width="stretch", hide_index=True)
            else:
                st.info("No schema detected. Include CREATE TABLE statements or markdown tables with "
                        "Column and Type headers.")
            if profile["endpoints"]:
                st.markdown("#### API endpoints")
                st.dataframe(pd.DataFrame(profile["endpoints"], columns=["Method", "Path"]),
                             width="stretch", hide_index=True)

        with tab_generate:
            targets = ["VBA (ADO)", "T-SQL scripts", "Python (pyodbc)", "Python (REST API)", "Connection examples"]
            target = st.selectbox("Technology", targets, key="doc_target")
            if target == "Python (REST API)" and not profile["endpoints"]:
                st.info("No REST endpoints were found in the documentation.")
            if profile["schema"]:
                table_name = st.selectbox("Table", list(profile["schema"].keys()), key="doc_table")
                columns = profile["schema"][table_name]
            else:
                table_name = st.text_input("Table name", value="dbo.Records", key="doc_table_manual")
                col_text = st.text_input("Columns (name:type[:pk], ...)",
                                         value="Id:int:pk, Name:nvarchar(100), CreatedAt:datetime",
                                         key="doc_cols_manual")
                columns = parse_column_spec(col_text)
            if st.button("Generate code", type="primary", disabled=not columns):
                st.session_state.doc_code = generate_artifact(profile, target, table_name, columns)
            artifact = st.session_state.doc_code
            if artifact:
                st.markdown(f"#### {artifact['title']}")
                for note in artifact["notes"]:
                    st.caption(note)
                st.code(artifact["code"], language=artifact["language"])
                st.download_button("Download", data=artifact["code"].encode("utf-8"),
                                   file_name=artifact["filename"], mime="text/plain")
                st.caption("Step-by-step: " + " → ".join(profile["steps"][:3]) + " …")

        with tab_validate:
            pasted_code = st.text_area(
                "Code to validate", height=260, key="doc_validate_code",
                placeholder="Paste VBA, SQL, or Python. Leave blank to validate the last generated artifact.")
            if st.button("Validate against documentation", type="primary"):
                target_code = pasted_code.strip() or (st.session_state.doc_code or {}).get("code", "")
                if not target_code:
                    st.warning("Nothing to validate. Paste code or generate an artifact first.")
                else:
                    st.session_state.doc_validation = validate_code(target_code, profile)
            results = st.session_state.doc_validation
            if results:
                counts = {s: sum(1 for r in results if r["status"] == s) for s in ("PASS", "WARN", "FAIL")}
                c1, c2, c3 = st.columns(3)
                c1.metric("Pass", counts["PASS"])
                c2.metric("Warnings", counts["WARN"])
                c3.metric("Failures", counts["FAIL"])
                css = {"PASS": "success-card", "WARN": "warning-card", "FAIL": "issue-card"}
                for r in results:
                    st.markdown(f'<div class="{css[r["status"]]}"><b>{r["status"]}</b> · '
                                f'{html.escape(r["message"])}</div>', unsafe_allow_html=True)

        with tab_report:
            st.markdown("#### Integration issues")
            if not profile["issues"]:
                st.markdown('<div class="success-card">No integration issues were detected.</div>',
                            unsafe_allow_html=True)
            for issue in profile["issues"]:
                css = "issue-card" if issue["severity"] in ("Critical", "High") else "warning-card"
                pill = issue["severity"].lower()
                st.markdown(
                    f'<div class="{css}"><span class="pill pill-{pill}">{issue["severity"]}</span> '
                    f'<b>{html.escape(issue["title"])}</b><br>'
                    f'Recommendation: {html.escape(issue["recommendation"])}</div>',
                    unsafe_allow_html=True)
            report_md = build_report(profile, st.session_state.doc_validation, st.session_state.doc_code)
            with st.expander("Preview implementation report"):
                st.markdown(report_md)
            st.download_button("Download implementation report (.md)", data=report_md.encode("utf-8"),
                               file_name="implementation_report.md", mime="text/markdown")