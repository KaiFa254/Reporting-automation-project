# Automated Accounting Reporting Pipeline

## Overview

This project simulates an end-to-end ERP-style Accounting Reporting Pipeline using Python.

The solution extracts General Ledger (GL) transactions, performs financial transformations, validates accounting data, generates Profit & Loss statements, performs variance analysis, creates AI-generated management commentary, exports professional Excel and PDF reports, and automatically distributes reports via email.

The project demonstrates how traditional accounting and finance reporting processes can be automated using Python.

---

## Business Problem

Finance teams often spend significant time:

- Extracting GL data
- Building P&L reports
- Performing variance analysis
- Writing management commentary
- Formatting Excel reports
- Creating PDF management packs
- Distributing reports via email

This project automates the entire workflow.

---

## Solution Architecture

```text
ERP / GL Data
       │
       ▼
ETL & Data Validation
       │
       ▼
Chart of Accounts Mapping
       │
       ▼
Trial Balance
       │
       ▼
Profit & Loss Statement
       │
       ▼
Variance Analysis
       │
       ▼
AI Commentary
       │
       ▼
Excel Report
       │
       ▼
PDF Report
       │
       ▼
Email Distribution
```

---

## Features

### Phase 1: Data Extraction & Transformation

- Load General Ledger data from Excel
- Convert date fields
- Create Year and Month dimensions
- Create Month Name fields
- Perform data cleansing

### Phase 2: Chart of Accounts Mapping

Map accounts into reporting categories:

- Revenue
- COGS
- OPEX

### Phase 3: Data Validation

- Missing account mapping checks
- Null checks
- Debit/Credit generation
- Trial Balance creation

### Phase 4: Profit & Loss Statement

Automatically calculates:

- Revenue
- Cost of Goods Sold (COGS)
- Gross Profit
- Operating Expenses
- EBITDA

### Phase 5: Variance Analysis

Performs month-over-month comparison:

- Revenue Variance
- Expense Variance
- Cost Variance
- Variance Percentage

### Phase 6: AI Commentary

Uses a Large Language Model (LLM) through HuggingFace Inference Router.

Generates:

- Executive Summary
- Performance Commentary
- Cost Analysis
- Risk Indicators
- CFO Insights

### Phase 7: Excel Automation

Creates a fully formatted Excel workbook.

Includes:

- P&L Sheet
- Variance Analysis Sheet
- Financial Formatting
- Conditional Formatting
- Embedded Charts

### Phase 8: PDF Reporting

Creates a management-ready PDF report.

Includes:

- Financial Summary
- P&L Table
- AI Commentary
- Professional Formatting

### Phase 9: Email Automation

Supports two methods:

#### Option A: Outlook Automation

- Windows
- Outlook Installed
- Corporate Environment

#### Option B: SMTP Automation

- Office365
- Gmail
- Linux
- Cloud Servers

### Phase 10: Pipeline Orchestration

Runs the complete workflow using a single command:

```python
run_pipeline()
```

---

## Technologies Used

### Programming

- Python 3

### Data Processing

- Pandas
- NumPy

### AI

- OpenAI SDK
- HuggingFace Inference Router

### Reporting

- XlsxWriter
- ReportLab

### Email Automation

- pywin32
- smtplib

### Environment Management

- python-dotenv

---

## Project Structure

```text
Automated-Accounting-Pipeline/
│
├── notebook/
│   └── Accounting_Pipeline.ipynb
│
├── data/
│   └── Sample_GL_Data.xlsx
│
├── reports/
│   ├── Financial_Report.xlsx
│   └── Management_Report.pdf
│
├── logs/
│   └── pipeline.log
│
├── .env
├── requirements.txt
├── README.md
│
└── run_pipeline.py
```

---

## Installation

### Clone Repository

```bash
git clone https://github.com/yourusername/Automated-Accounting-Pipeline.git
```

### Create Conda Environment

```bash
conda create -n accounting-pipeline python=3.12
conda activate accounting-pipeline
```

### Install Dependencies

```bash
pip install -r requirements.txt
```

---

## Environment Variables

Create a `.env` file in the project root.

```env
HF_TOKEN=your_huggingface_token
SMTP_PASSWORD=your_email_password
```

---

## Running the Project

### Jupyter Notebook Version

```bash
jupyter notebook
```

Open:

```text
Accounting_Pipeline.ipynb
```

Run all cells.

---

### Pipeline Version

```bash
python run_pipeline.py
```

---

## Example P&L Output

| Line Item | Amount |
|------------|---------:|
| Revenue | 800,000 |
| COGS | -200,000 |
| Gross Profit | 600,000 |
| Operating Expense | -120,000 |
| EBITDA | 480,000 |

---

## Example Variance Analysis

| Category | May | June | Variance |
|-----------|---------:|---------:|---------:|
| Revenue | 800,000 | 950,000 | 150,000 |
| OPEX | -120,000 | -150,000 | -30,000 |
| COGS | -200,000 | -250,000 | -50,000 |

---

## Sample AI Commentary

> Revenue increased by 18.75% month-over-month. However, operating expenses and cost of goods sold increased by 25%, indicating pressure on profitability. Management should focus on cost containment initiatives to preserve margins while sustaining revenue growth.

---

## Future Enhancements

- SQL Database Integration
- SAP Integration
- Oracle ERP Integration
- Microsoft Dynamics 365 Integration
- Budget vs Actual Analysis
- Forecasting Models
- Power BI Integration
- Scheduled Reporting
- RM-Level Personalized Report Distribution
- Cloud Deployment

---

## Skills Demonstrated

This project demonstrates:

- Financial Reporting
- Accounting Automation
- ETL Development
- Data Validation
- Variance Analysis
- Python Programming
- Pandas
- Excel Automation
- PDF Generation
- AI Integration
- Email Automation
- Workflow Orchestration

---

## Author

**Erastus Kaiba Njuguna**

- Economist
- Banker
- Data Analyst
- Data Science Student

Kenya 🇰🇪

---

## License

This project is intended for educational and portfolio purposes.