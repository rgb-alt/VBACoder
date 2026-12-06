# VBA Database Expert

A Streamlit application for analyzing, documenting, troubleshooting, and generating solutions involving VBA, SQL, ODBC, and Excel-to-database integrations. The application helps developers assess code quality, diagnose connectivity issues, generate VBA automation modules, and produce technical documentation for database-driven Excel solutions.

> 🚀 Live Demo: https://vbacoder.streamlit.app/

---

## 📖 Overview

VBA Database Expert is an all-in-one toolkit designed for developers, analysts, and Excel power users who work with VBA, SQL databases, and ODBC connections. It combines code analysis, troubleshooting, documentation generation, and automation code creation into a single Streamlit application.

All analysis is performed locally within the application and does not rely on external AI services.

---

## ✨ Features

### 🔍 VBA Analyzer
Analyze VBA code and identify:

- Security risks
- Performance bottlenecks
- Maintainability concerns
- Recommended improvements

### 🗄️ SQL Analyzer
Review SQL queries and:

- Detect performance issues
- Identify potential safety concerns
- Explain query structure
- Improve readability and optimization

### 🔌 ODBC Troubleshooter
Validate database connectivity by:

- Checking connection strings
- Diagnosing common ODBC errors
- Suggesting troubleshooting actions

### 🔄 Database Communication Review
Evaluate VBA database interaction code for:

- Transaction handling
- Parameterized queries
- Resource cleanup
- Connection management best practices

### 📊 Excel VBA Generator

Generate starter VBA modules by:

- Profiling uploaded Excel workbooks
- Extracting workbook structure
- Creating `.bas` automation modules
- Converting plain-language requirements into VBA code

### 📝 Documentation Studio

Generate implementation-ready documentation by:

- Extracting schema and business rules from documents
- Generating matching VBA and SQL code
- Validating code against documentation
- Producing implementation reports

### 📑 Reports

- Export analysis history to CSV
- Download PDF reports for individual analyses
- Generate implementation summaries

---

## 🛠️ Tech Stack

### Frontend
- Streamlit

### Backend
- Python

### Database Technologies
- SQL
- ODBC

### Automation
- VBA
- Microsoft Excel

### Reporting
- CSV Export
- PDF Generation

---

## ⚙️ How to Run Locally

### Prerequisites

- Python 3.x
- pip package manager

### Clone the Repository

```bash
git clone https://github.com/your-username/vba-database-expert.git
cd vba-database-expert
```

### Install Dependencies

```bash
py -m pip install -r requirements.txt
```

### Optional Dependencies

Install these packages for document-processing features:

```bash
pip install pypdf python-docx
```

| Package | Purpose |
|----------|----------|
| pypdf | PDF document upload support |
| python-docx | DOCX document upload support |

### Run the Application

```bash
py -m streamlit run vbacoder.py
```

### Access the Application

Open your browser and navigate to:

```text
http://localhost:8501
```

---

## 📂 Repository Structure

```text
.
├── vbacoder.py
├── requirements.txt
├── README.md
└── .devcontainer/
```

| File | Description |
|--------|-------------|
| `vbacoder.py` | Main Streamlit application |
| `requirements.txt` | Project dependencies |
| `README.md` | Project documentation |
| `.devcontainer/` | Development container configuration |

---

## 🎯 Problem Solved

Working with VBA applications that communicate with databases often requires multiple tools for:

- Code reviews
- SQL validation
- Connection troubleshooting
- Documentation creation
- VBA code generation

VBA Database Expert consolidates these activities into a single application, reducing development effort and improving consistency across projects.

---

## 💡 Key Skills Demonstrated

- Python Development
- Streamlit Application Development
- VBA Automation
- SQL Analysis
- ODBC Connectivity
- Database Integration
- Static Code Analysis
- Technical Documentation
- Report Generation
- Software Tool Development

---

## 🏆 Project Highlights

- Developed a multi-tool platform for VBA and database developers.
- Automated analysis of VBA and SQL code.
- Implemented ODBC connection troubleshooting workflows.
- Built Excel workbook profiling and VBA generation capabilities.
- Added documentation extraction and validation functionality.
- Created downloadable PDF and CSV reporting features.
- Designed as a local-first application without external service dependencies.

---

## 🌐 Live Demo

**Application:** https://vbacoder.streamlit.app/

---

## 🚀 Future Enhancements

- Additional database drivers support
- Advanced SQL optimization recommendations
- Expanded VBA security analysis
- Batch workbook processing
- Enhanced reporting and visualizations

---
## 📄 License

This project is intended for educational, portfolio, and development purposes.
