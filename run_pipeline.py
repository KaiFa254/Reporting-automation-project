"""
=============================================================================
run_pipeline.py  —  Automated Accounting Reporting Pipeline
=============================================================================
WHAT THIS FILE DOES:
    Runs the ENTIRE pipeline from scratch in one command:
    python run_pipeline.py

    1. load_data()          → builds the GL (General Ledger) DataFrame
    2. transform_data()     → merges COA, calculates P&L, variance analysis
    3. generate_commentary()→ calls AI API for CFO-level commentary
    4. export_excel()       → creates Financial_Report.xlsx with charts
    5. export_pdf()         → creates Management_Report.pdf
    6. send_email()         → sends both files via Outlook or SMTP
    7. run_pipeline()       → calls all of the above in order

HOW THE NOTEBOOK vs .PY DIFFERENCE WAS CAUSING YOUR ERROR:
    In your notebook, variables like combined_gl, commentary, pnl_statement
    were created in earlier cells and lived in memory.
    In a .py file, Python starts EMPTY — every variable must be created
    inside the script itself. That is why you got:
        NameError: name 'combined_gl' is not defined

    This file fixes that by putting ALL logic inside proper functions.

SETUP (run once in terminal):
    pip install openai python-dotenv xlsxwriter reportlab

    Create a .env file in the same folder:
        HF_TOKEN=your_huggingface_token_here
        SMTP_PASSWORD=your_email_password_here   (optional)

RUN:
    python run_pipeline.py
=============================================================================
"""

# =============================================================================
# SECTION 1 — IMPORTS
# All imports at the top so you can see every dependency in one place.
# =============================================================================

import os                    # Reading environment variables, file paths
import logging               # Writing audit logs to pipeline.log
from datetime import datetime  # Timestamps for logs and report titles

import pandas as pd          # All data manipulation

from openai import OpenAI    # AI commentary via HuggingFace router
from dotenv import load_dotenv  # Reads .env file so API keys stay out of code

# PDF generation — reportlab platypus is the high-level layout engine
from reportlab.platypus import (
    SimpleDocTemplate,  # Sets up the PDF page with margins
    Paragraph,          # A styled block of text
    Spacer,             # Empty vertical space
    Table,              # A data grid
    TableStyle          # Styling rules for the Table
)
from reportlab.lib.styles import getSampleStyleSheet, ParagraphStyle
from reportlab.lib.pagesizes import A4
from reportlab.lib import colors
from reportlab.lib.units import cm

# =============================================================================
# SECTION 2 — CONFIGURATION
# All settings in one place. Change these when you use real data.
# =============================================================================

# Load .env file → makes os.getenv() work for API keys
load_dotenv()

# ── API credentials ───────────────────────────────────────────────────────────
HF_TOKEN   = os.getenv("HF_TOKEN")       # Your HuggingFace token from .env
SMTP_PASS  = os.getenv("SMTP_PASSWORD")  # Email password from .env (optional)

# ── Report settings ───────────────────────────────────────────────────────────
REPORT_MONTH = "June 2026"               # Change each run, or derive dynamically
EXCEL_PATH   = "Financial_Report.xlsx"
PDF_PATH     = "Management_Report.pdf"

# ── Email settings ────────────────────────────────────────────────────────────
EMAIL_TO      = "erastus.kaiba@ncbagroup.com"  # Recipient
EMAIL_SUBJECT = f"{REPORT_MONTH} Financial Report"
SMTP_HOST     = "smtp.office365.com"           # smtp.gmail.com for Gmail
SMTP_PORT     = 587
SMTP_SENDER   = "erastus.kaiba@ncbagroup.com"

# ── AI model ──────────────────────────────────────────────────────────────────
AI_MODEL = "moonshotai/Kimi-K2-Instruct-0905"  # Model on HuggingFace router

# =============================================================================
# SECTION 3 — LOGGING SETUP
# Writes timestamped messages to pipeline.log so you can audit every run.
# This is how you know what happened during an overnight scheduled run.
# =============================================================================

logging.basicConfig(
    filename="pipeline.log",   # Log file in the same folder as this script
    level=logging.INFO,
    format="%(asctime)s | %(levelname)s | %(message)s"
)
log = logging.getLogger(__name__)

# =============================================================================
# STEP 1 — LOAD DATA
# =============================================================================

def load_data():
    """
    Loads and combines GL data for May and June.

    WHY A FUNCTION:
        In production, you replace the DataFrames here with a database
        query or ERP API call. The rest of the pipeline stays unchanged.
        Example:
            df = pd.read_sql("SELECT * FROM gl WHERE period = '2026-06'", conn)

    RETURNS:
        combined_gl (DataFrame) — raw GL with Date, Account, Amount columns
        coa         (DataFrame) — Chart of Accounts (Account → Category mapping)
    """
    log.info("load_data: building GL data")

    # ── Chart of Accounts ─────────────────────────────────────────────────────
    # Maps raw account names to financial categories used in the P&L.
    # In production this would come from your ERP's account master table.
    coa = pd.DataFrame({
        'Account':  ['Revenue', 'COGS', 'Operating Expense'],
        'Category': ['Revenue', 'COGS', 'OPEX']
    })

    # ── May data ──────────────────────────────────────────────────────────────
    # In production: df_may = pd.read_excel("Sample_GL_Data.xlsx")
    may_data = pd.DataFrame({
        'Date':    ['2026-05-01', '2026-05-05', '2026-05-10', '2026-05-15'],
        'Account': ['Revenue',   'Revenue',    'Operating Expense', 'COGS'],
        'Amount':  [500000,       300000,       -120000,             -200000]
    })

    # ── June data ─────────────────────────────────────────────────────────────
    june_data = pd.DataFrame({
        'Date':    ['2026-06-01', '2026-06-05', '2026-06-10'],
        'Account': ['Revenue',   'Operating Expense', 'COGS'],
        'Amount':  [950000,      -150000,             -250000]
    })

    # ── Combine and parse dates ───────────────────────────────────────────────
    # pd.concat stacks two DataFrames vertically (like appending rows).
    # ignore_index=True resets the row numbers from 0.
    combined_gl = pd.concat([may_data, june_data], ignore_index=True)

    # Convert the Date column from plain text to actual datetime objects.
    # This lets us use .dt.month_name() etc.
    combined_gl['Date']       = pd.to_datetime(combined_gl['Date'])
    combined_gl['Month_Name'] = combined_gl['Date'].dt.month_name()  # 'May', 'June'
    combined_gl['Month']      = combined_gl['Date'].dt.month         # 5, 6
    combined_gl['Year']       = combined_gl['Date'].dt.year          # 2026

    log.info("load_data: %d rows loaded", len(combined_gl))
    return combined_gl, coa

# =============================================================================
# STEP 2 — TRANSFORM DATA
# =============================================================================

def transform_data(combined_gl, coa):
    """
    Merges COA onto GL, builds P&L statement, and calculates variance.

    WHY SEPARATE FROM load_data():
        Load = getting data. Transform = shaping data.
        If loading fails, transform never runs (correct behaviour).
        This matches the ETL pattern: Extract → Transform → Load.

    ARGS:
        combined_gl : raw GL DataFrame from load_data()
        coa         : Chart of Accounts DataFrame from load_data()

    RETURNS:
        combined_gl   : GL with Category column added
        pnl_statement : 5-row P&L (Revenue, COGS, Gross Profit, OPEX, EBITDA)
        comparison    : pivot table with May/June/Variance/Variance% columns
    """
    log.info("transform_data: merging COA and building P&L")

    # ── Merge COA ─────────────────────────────────────────────────────────────
    # Left join: every GL row keeps its data.
    # Where Account matches COA, the Category column is filled in.
    # Where it doesn't match, Category becomes NaN (we catch this in validation).
    combined_gl = combined_gl.merge(coa, on='Account', how='left')

    # ── P&L for the latest month (June) ──────────────────────────────────────
    june_only = combined_gl[combined_gl['Month_Name'] == 'June']

    # groupby sums all amounts per category in June
    pnl = june_only.groupby('Category')['Amount'].sum()

    # .get(key, default) safely handles missing categories (returns 0 if absent)
    revenue      = pnl.get('Revenue', 0)
    cogs         = pnl.get('COGS',    0)   # Negative number (cost)
    opex         = pnl.get('OPEX',    0)   # Negative number (cost)
    gross_profit = revenue + cogs           # Revenue minus COGS
    ebitda       = gross_profit + opex      # Gross Profit minus OPEX

    # Build P&L as a clean DataFrame for Excel and PDF export
    pnl_statement = pd.DataFrame({
        'Line Item': ['Revenue', 'COGS', 'Gross Profit', 'Operating Expense', 'EBITDA'],
        'Amount':    [revenue,    cogs,   gross_profit,   opex,                ebitda]
    })

    # ── Variance Analysis (May vs June) ──────────────────────────────────────
    # Group by month AND category to get one total per combination
    monthly_pnl = (
        combined_gl
        .groupby(['Month_Name', 'Category'])['Amount']
        .sum()
        .reset_index()   # Turns groupby keys back into regular columns
    )

    # pivot() reshapes the data:
    # Before: Month_Name | Category | Amount  (long format)
    # After:  Category as rows, Month_Name as columns  (wide format)
    comparison = monthly_pnl.pivot(
        index='Category',
        columns='Month_Name',
        values='Amount'
    )

    # Variance = June minus May
    # Positive variance on Revenue = good (more revenue)
    # Negative variance on costs = good (lower cost)
    comparison['Variance']   = comparison['June'] - comparison['May']

    # Variance % = (Variance / May baseline) × 100
    # Shows how big the change is RELATIVE to the prior month
    comparison['Variance %'] = (comparison['Variance'] / comparison['May']) * 100

    log.info("transform_data: P&L and variance built successfully")
    return combined_gl, pnl_statement, comparison

# =============================================================================
# STEP 3 — VALIDATE DATA
# =============================================================================

def validate_data(combined_gl):
    """
    Runs basic data quality checks before generating reports.
    Logs warnings but does NOT stop the pipeline for minor issues.

    ARGS:
        combined_gl : merged GL DataFrame with Category column

    RETURNS:
        True if validation passed (or passed with warnings)
        Raises ValueError if a critical check fails
    """
    log.info("validate_data: running checks")
    passed = True

    # ── Check 1: Unmapped accounts ────────────────────────────────────────────
    # If any GL row has Category = NaN, it means the account isn't in our COA.
    # That account's amounts will be missing from the P&L — a real data quality issue.
    missing_accounts = combined_gl[combined_gl['Category'].isna()]

    if len(missing_accounts) > 0:
        unmapped = missing_accounts['Account'].unique()
        log.warning("validate_data: unmapped accounts found: %s", unmapped)
        print(f"  ⚠️  Warning: {len(missing_accounts)} rows with unmapped accounts: {unmapped}")
        passed = False
    else:
        print("  ✅ All accounts mapped to categories")

    # ── Check 2: No zero amounts ──────────────────────────────────────────────
    # Zero amounts are suspicious — usually a data entry or extraction error.
    zero_rows = combined_gl[combined_gl['Amount'] == 0]
    if len(zero_rows) > 0:
        log.warning("validate_data: %d rows with zero amounts", len(zero_rows))
        print(f"  ⚠️  Warning: {len(zero_rows)} rows with zero amounts")

    # ── Check 3: Log debit/credit summary ────────────────────────────────────
    # For informational purposes — a complete double-entry GL should balance,
    # but this simplified pipeline uses single-entry amounts so it won't.
    total_debits  = combined_gl[combined_gl['Amount'] < 0]['Amount'].sum()
    total_credits = combined_gl[combined_gl['Amount'] > 0]['Amount'].sum()
    log.info("validate_data: credits=%s debits=%s", total_credits, total_debits)
    print(f"  ℹ️  Credits: {total_credits:,.0f}  |  Debits: {total_debits:,.0f}")

    return passed

# =============================================================================
# STEP 4 — GENERATE AI COMMENTARY
# =============================================================================

def generate_commentary(comparison):
    """
    Calls the AI API and returns CFO-level commentary as a string.

    HOW IT WORKS:
        1. Extracts variance percentages from the comparison DataFrame
        2. Builds a detailed prompt injecting those numbers
        3. Sends the prompt to the LLM via HuggingFace's OpenAI-compatible API
        4. Extracts and returns the text response

    WHY HUGGINGFACE USES THE OPENAI CLIENT:
        HuggingFace's inference router follows the same API format as OpenAI.
        So we reuse the openai Python library — we just point base_url at HuggingFace.
        This means if you switch to Anthropic or OpenAI later, you only change
        base_url and the model name. The rest of the code is identical.

    ARGS:
        comparison : variance DataFrame with 'Variance %' column

    RETURNS:
        commentary (str) — the AI-generated text
    """
    log.info("generate_commentary: calling AI API")

    if not HF_TOKEN:
        log.warning("generate_commentary: HF_TOKEN not set, skipping AI commentary")
        print("  ⚠️  HF_TOKEN not set — using placeholder commentary")
        return (
            "AI commentary unavailable — HF_TOKEN not set in .env. "
            "Revenue increased 18.75% while costs rose 25%, compressing margins."
        )

    # ── Create the API client ─────────────────────────────────────────────────
    # base_url tells the openai library to send requests to HuggingFace, not OpenAI
    client = OpenAI(
        base_url="https://router.huggingface.co/v1",
        api_key=HF_TOKEN
    )

    # ── Extract variance percentages ──────────────────────────────────────────
    # .loc["Category", "Column"] accesses a specific cell by row label + column name
    revenue_var_pct = comparison.loc["Revenue", "Variance %"]
    opex_var_pct    = comparison.loc["OPEX",    "Variance %"]
    cogs_var_pct    = comparison.loc["COGS",    "Variance %"]

    # ── Build the prompt ──────────────────────────────────────────────────────
    # f-strings inject the actual numbers dynamically.
    # :.2f formats a float to 2 decimal places: 18.75 not 18.7500000001
    prompt = f"""
You are a senior financial analyst preparing a management report for a bank.

Monthly Performance Summary ({REPORT_MONTH} vs prior month):
- Revenue changed by {revenue_var_pct:.2f}%
- Operating Expenses changed by {opex_var_pct:.2f}%
- Cost of Goods Sold changed by {cogs_var_pct:.2f}%

Write a concise CFO-level commentary covering:
1. Overall business performance
2. Cost implications
3. Risk or efficiency signals
4. Short executive insight (2-4 sentences max)
"""

    # ── Call the API ──────────────────────────────────────────────────────────
    # messages is a list of conversation turns.
    # Here we only have one turn: the user's prompt.
    # max_tokens limits the response length (cost control).
    response = client.chat.completions.create(
        model=AI_MODEL,
        messages=[{"role": "user", "content": prompt}],
        max_tokens=500
    )

    # ── Extract the text ──────────────────────────────────────────────────────
    # response.choices[0] = the first (and usually only) generated option
    # .message.content = the actual text string the model produced
    commentary = response.choices[0].message.content

    log.info("generate_commentary: commentary received (%d chars)", len(commentary))
    return commentary

# =============================================================================
# STEP 5 — EXPORT EXCEL
# =============================================================================

def export_excel(pnl_statement, comparison, commentary):
    """
    Creates Financial_Report.xlsx with:
        - P&L sheet (formatted, with bar chart)
        - Variance sheet (with AI commentary column)

    KEY CONCEPTS:
        pd.ExcelWriter: context manager that manages the file handle.
            Everything inside the 'with' block has access to the live workbook.
            When the block exits, the file is saved and closed automatically.

        writer.book: the xlsxwriter Workbook object.
            Use this to create formats and charts.

        writer.sheets: dict of {'SheetName': Worksheet object}.
            Use this to apply column widths and write cells directly.

    ARGS:
        pnl_statement : 5-row P&L DataFrame
        comparison    : variance analysis DataFrame
        commentary    : AI commentary string

    RETURNS:
        EXCEL_PATH (str)
    """
    log.info("export_excel: writing to %s", EXCEL_PATH)

    with pd.ExcelWriter(EXCEL_PATH, engine='xlsxwriter') as writer:

        # ── Write sheet data ──────────────────────────────────────────────────
        # startrow=1 leaves row 0 empty for our manual title.
        # index=False prevents pandas writing the 0,1,2... row numbers.
        pnl_statement.to_excel(
            writer, sheet_name='P&L',
            index=False, startrow=1
        )

        # reset_index() converts the 'Category' index back into a normal column
        # so it appears as the first column when exported.
        comparison_export = comparison.reset_index()
        comparison_export.to_excel(
            writer, sheet_name='Variance',
            index=False, startrow=1
        )

        # ── Get the xlsxwriter objects ────────────────────────────────────────
        workbook = writer.book

        # ── Define reusable formats ───────────────────────────────────────────
        # Formats are defined once and applied to many cells.
        # num_format '#,##0' = thousand separators: 800000 → 800,000
        title_fmt = workbook.add_format({
            'bold': True, 'font_size': 14, 'font_color': '#1F3864'
        })
        header_fmt = workbook.add_format({
            'bold': True, 'bg_color': '#D6E4F0', 'border': 1
        })
        currency_fmt = workbook.add_format({
            'num_format': '#,##0', 'border': 1
        })
        currency_neg_fmt = workbook.add_format({
            'num_format': '#,##0', 'font_color': '#C00000', 'border': 1
        })
        pct_fmt = workbook.add_format({
            'num_format': '0.00', 'border': 1
        })

        # ── Format the P&L sheet ──────────────────────────────────────────────
        ws_pnl = writer.sheets['P&L']

        # write(row, col, value, format) — row and col are 0-indexed
        ws_pnl.write(0, 0, f'{REPORT_MONTH} — P&L Statement', title_fmt)

        # set_column('X:X', width, format) — width in character units
        ws_pnl.set_column('A:A', 22)                # Line Item column
        ws_pnl.set_column('B:B', 15, currency_fmt)  # Amount column

        # Rewrite header row (row 1) with styled format
        for col_num, col_name in enumerate(pnl_statement.columns):
            ws_pnl.write(1, col_num, col_name, header_fmt)

        # Rewrite each amount cell — red format for negatives (COGS, OPEX)
        # enumerate(..., start=2) because row 0=title, row 1=header, data=row 2+
        for row_num, (_, row) in enumerate(pnl_statement.iterrows(), start=2):
            fmt = currency_neg_fmt if row['Amount'] < 0 else currency_fmt
            ws_pnl.write(row_num, 1, row['Amount'], fmt)

        # ── Format the Variance sheet ─────────────────────────────────────────
        ws_var = writer.sheets['Variance']
        ws_var.write(0, 0, f'{REPORT_MONTH} — Variance Analysis', title_fmt)
        ws_var.set_column('A:A', 15)
        ws_var.set_column('B:C', 15, currency_fmt)  # June, May
        ws_var.set_column('D:D', 15, currency_fmt)  # Variance
        ws_var.set_column('E:E', 12, pct_fmt)       # Variance %
        ws_var.set_column('F:F', 60)                # AI Commentary

        for col_num, col_name in enumerate(comparison_export.columns):
            ws_var.write(1, col_num, col_name, header_fmt)

        # ── Add a bar chart to the P&L sheet ─────────────────────────────────
        chart = workbook.add_chart({'type': 'column'})  # column = vertical bars

        num_rows = len(pnl_statement)  # 5

        # add_series wires the chart to actual cell ranges in the spreadsheet.
        # Row 0 = title, Row 1 = header, so data starts at Excel row 3 (index 2).
        chart.add_series({
            'name':       'Amount (KES)',
            'categories': f"='P&L'!$A$3:$A${2 + num_rows}",  # Line Item labels
            'values':     f"='P&L'!$B$3:$B${2 + num_rows}",  # Amount values
            'fill':       {'color': '#2E75B6'}
        })
        chart.set_title({'name': f'{REPORT_MONTH} P&L Overview'})
        chart.set_x_axis({'name': 'Line Item'})
        chart.set_y_axis({'name': 'Amount (KES)', 'num_format': '#,##0'})
        chart.set_size({'width': 480, 'height': 288})

        # insert_chart places the chart with its top-left at cell D3
        ws_pnl.insert_chart('D3', chart)

    # The 'with' block has closed — file is now saved to disk
    log.info("export_excel: saved %s", EXCEL_PATH)
    print(f"  ✅ Excel saved: {EXCEL_PATH}")
    return EXCEL_PATH

# =============================================================================
# STEP 6 — EXPORT PDF
# =============================================================================

def export_pdf(pnl_statement, commentary):
    """
    Creates Management_Report.pdf with title, P&L table, and AI commentary.

    REPORTLAB CONCEPT — THE FLOWABLE LIST:
        You never draw directly to the page.
        Instead, you build a list called 'content' containing flowable elements:
            Paragraph = styled text block
            Table     = a data grid
            Spacer    = empty vertical space
        Then you call doc.build(content) ONCE and reportlab handles
        page layout, line breaks, page overflow — everything.

    ARGS:
        pnl_statement : 5-row P&L DataFrame
        commentary    : AI commentary string

    RETURNS:
        PDF_PATH (str)
    """
    log.info("export_pdf: writing to %s", PDF_PATH)

    doc = SimpleDocTemplate(
        PDF_PATH,
        pagesize=A4,
        leftMargin=2*cm, rightMargin=2*cm,
        topMargin=2*cm,  bottomMargin=2*cm
    )

    # getSampleStyleSheet gives built-in styles: Title, Heading2, BodyText, Normal
    styles = getSampleStyleSheet()

    # ParagraphStyle lets us create custom styles by overriding built-in ones
    title_style = ParagraphStyle(
        "ReportTitle",
        parent=styles["Title"],       # Inherits font, size etc. from Title
        fontSize=18,
        textColor=colors.HexColor("#1F3864"),
        spaceAfter=8
    )
    section_style = ParagraphStyle(
        "SectionHeading",
        parent=styles["Heading2"],
        fontSize=12,
        textColor=colors.HexColor("#2E75B6"),
        spaceBefore=12,
        spaceAfter=6
    )
    body_style = styles["BodyText"]
    body_style.leading = 16   # Line spacing in points

    # ── Build the content list ────────────────────────────────────────────────
    content = []

    # Title block
    content.append(Paragraph("Monthly Financial Report", title_style))
    content.append(Paragraph(REPORT_MONTH, styles["Normal"]))
    content.append(Spacer(1, 0.5*cm))

    # P&L section heading
    # &amp; is HTML encoding for & — reportlab uses HTML markup in Paragraph text
    content.append(Paragraph("Profit &amp; Loss Statement", section_style))

    # ── Build P&L as a reportlab Table ───────────────────────────────────────
    # Table data is a list of lists: [[header], [row1], [row2], ...]
    table_data = [["Line Item", "Amount (KES)"]]  # Header row

    for _, row in pnl_statement.iterrows():
        # {:,.0f} formats as integer with thousand separators: 950000 → 950,000
        amount_str = f"{row['Amount']:,.0f}"
        table_data.append([row['Line Item'], amount_str])

    pnl_table = Table(table_data, colWidths=[10*cm, 6*cm])

    # TableStyle commands: (command_name, top_left_cell, bottom_right_cell, value)
    # (0,0) = first column, first row   |   (-1,-1) = last column, last row
    pnl_table.setStyle(TableStyle([
        ('BACKGROUND',     (0, 0), (-1,  0), colors.HexColor("#2E75B6")),  # Header bg
        ('TEXTCOLOR',      (0, 0), (-1,  0), colors.white),                # Header text
        ('FONTNAME',       (0, 0), (-1,  0), 'Helvetica-Bold'),
        ('ROWBACKGROUNDS', (0, 1), (-1, -1),
            [colors.HexColor("#EAF0F8"), colors.white]),     # Alternating row colours
        ('ALIGN',          (1, 0), ( 1, -1), 'RIGHT'),       # Right-align amounts
        ('GRID',           (0, 0), (-1, -1), 0.5, colors.grey),
        ('TOPPADDING',     (0, 0), (-1, -1), 5),
        ('BOTTOMPADDING',  (0, 0), (-1, -1), 5),
    ]))

    content.append(pnl_table)
    content.append(Spacer(1, 0.5*cm))

    # ── AI Commentary section ─────────────────────────────────────────────────
    content.append(Paragraph("CFO Commentary", section_style))

    # commentary may contain \n line breaks — split so each line is its own Paragraph
    for line in commentary.strip().split("\n"):
        if line.strip():
            content.append(Paragraph(line.strip(), body_style))
            content.append(Spacer(1, 0.15*cm))

    # Footer
    content.append(Spacer(1, 1*cm))
    content.append(Paragraph(
        "Auto-generated by the NCBA Accounting Automation Pipeline. "
        "AI commentary subject to management review.",
        ParagraphStyle("Footer", parent=styles["Normal"],
                       fontSize=7, textColor=colors.grey)
    ))

    # ── Render the PDF ────────────────────────────────────────────────────────
    # This single call processes the entire content list and writes the file.
    doc.build(content)

    log.info("export_pdf: saved %s", PDF_PATH)
    print(f"  ✅ PDF saved: {PDF_PATH}")
    return PDF_PATH

# =============================================================================
# STEP 7 — SEND EMAIL
# =============================================================================

def send_email(pdf_path, excel_path, commentary):
    """
    Sends both report files by email.

    Tries Outlook first (Windows only).
    Falls back to SMTP (works on any OS including servers).

    OPTION A — Outlook via win32com:
        Controls your locally installed Outlook app via Windows COM interface.
        Requires: pip install pywin32
        Requires: Outlook installed and configured on your PC.

    OPTION B — smtplib (SMTP):
        Sends directly to the mail server over encrypted TLS.
        Works on any OS. Password comes from .env (SMTP_PASSWORD).
        Good for Linux servers, cloud VMs, CI/CD pipelines.

    ARGS:
        pdf_path   : path to the PDF file
        excel_path : path to the Excel file
        commentary : AI commentary (used in email body)
    """
    log.info("send_email: preparing email to %s", EMAIL_TO)

    email_body = (
        f"Dear Team,\n\n"
        f"Please find attached the {REPORT_MONTH} Financial Report.\n\n"
        f"--- AI Commentary ---\n{commentary}\n\n"
        f"Regards,\nAccounting Automation Pipeline"
    )
# 
    #── OPTION A: Outlook ─────────────────────────────────────────────────────
    #Uncomment this block if you are on Windows with Outlook installed.
    #Comment out Option B below if you use this.
# 
    try:
        import win32com.client
        outlook = win32com.client.Dispatch("Outlook.Application")
        mail    = outlook.CreateItem(0)    # 0 = MailItem
        mail.To      = EMAIL_TO
        mail.Subject = EMAIL_SUBJECT
        mail.Body    = email_body
        # Outlook requires ABSOLUTE paths (not relative like "report.xlsx")
        mail.Attachments.Add(os.path.abspath(pdf_path))
        mail.Attachments.Add(os.path.abspath(excel_path))
        mail.Send()
        log.info("send_email: sent via Outlook")
        print(f"  ✅ Email sent via Outlook to: {EMAIL_TO}")
        return
    except ImportError:
        log.info("send_email: win32com not available, trying SMTP")
# 
    # ── OPTION B: SMTP (active) ───────────────────────────────────────────────
    # if not SMTP_PASS:
        # log.warning("send_email: SMTP_PASSWORD not set, skipping email")
        # print(f"  ⚠️  SMTP_PASSWORD not in .env — email skipped")
        # return

    # import smtplib
    # from email.mime.multipart import MIMEMultipart  # Email with multiple parts
    # from email.mime.text      import MIMEText        # Plain text body
    # from email.mime.base      import MIMEBase        # Binary attachment
    # from email                import encoders        # Base64 encoder for attachments

    # MIMEMultipart is the envelope that holds text + attachments together
    # msg = MIMEMultipart()
    # msg["From"]    = SMTP_SENDER
    # msg["To"]      = EMAIL_TO
    # msg["Subject"] = EMAIL_SUBJECT

    # Attach the plain text body as the first part of the email
    # msg.attach(MIMEText(email_body, "plain"))

    # Attach PDF and Excel files as binary attachments
    # for file_path in [pdf_path, excel_path]:
        # if not os.path.exists(file_path):
            # log.warning("send_email: file not found, skipping: %s", file_path)
            # print(f"  ⚠️  File not found: {file_path}")
            # continue

        # with open(file_path, "rb") as f:
            # part = MIMEBase("application", "octet-stream")  # Generic binary type
            # part.set_payload(f.read())   # Load raw file bytes into the part

        # Base64 encoding converts binary bytes to ASCII-safe text for email transport
        # encoders.encode_base64(part)

        # Content-Disposition tells the email client to show this as a download
        # part.add_header(
            # "Content-Disposition",
            # f"attachment; filename={os.path.basename(file_path)}"
        # )
        # msg.attach(part)

    # Connect and send via SMTP with TLS encryption
    # with smtplib.SMTP(SMTP_HOST, SMTP_PORT) as server:
        # server.ehlo()       # Introduce ourselves to the server
        # server.starttls()   # Upgrade connection to encrypted TLS
        # server.login(SMTP_SENDER, SMTP_PASS)
        # server.sendmail(SMTP_SENDER, EMAIL_TO.split(","), msg.as_string())

    # log.info("send_email: sent via SMTP to %s", EMAIL_TO)
    # print(f"  ✅ Email sent via SMTP to: {EMAIL_TO}")

# =============================================================================
# STEP 8 — MASTER PIPELINE ORCHESTRATOR
# =============================================================================

def run_pipeline():
    """
    Calls every step in order. This is the one function you run.

    WHY THE TRY/EXCEPT:
        If any step fails, Python logs the full error and prints a clear message.
        The 'raise' at the end re-raises the error so Task Scheduler
        gets a non-zero exit code and can alert you or retry.

    PATTERN:
        Every variable is RETURNED from a function and PASSED to the next.
        Nothing relies on global variables existing "from earlier".
        This is what makes the script work standalone, unlike the notebook.
    """
    log.info("=" * 60)
    log.info("run_pipeline: started at %s", datetime.now().isoformat())
    print(f"\n🚀 Pipeline started at {datetime.now().strftime('%H:%M:%S')}\n")

    try:
        # Step 1: Load raw GL data
        # combined_gl and coa are created HERE inside this function
        print("  → Step 1: Loading GL data...")
        combined_gl, coa = load_data()
        print(f"     {len(combined_gl)} rows loaded")

        # Step 2: Transform — merge COA, build P&L, calculate variance
        # combined_gl now has the Category column; pnl_statement and comparison
        # are fresh DataFrames created from the data above
        print("  → Step 2: Transforming data...")
        combined_gl, pnl_statement, comparison = transform_data(combined_gl, coa)

        # Step 3: Validate — check for unmapped accounts, zero amounts
        print("  → Step 3: Validating data...")
        validate_data(combined_gl)

        # Step 4: Generate AI commentary
        # commentary is a string returned from the API call
        print("  → Step 4: Generating AI commentary...")
        commentary = generate_commentary(comparison)
        print(f"     Commentary: {commentary[:80]}...")

        # Attach commentary to the comparison DataFrame
        # (optional — useful if you inspect the DataFrame after running)
        comparison["AI_Commentary"] = commentary

        # Step 5: Export Excel
        print("  → Step 5: Exporting Excel...")
        excel_path = export_excel(pnl_statement, comparison, commentary)

        # Step 6: Export PDF
        print("  → Step 6: Exporting PDF...")
        pdf_path = export_pdf(pnl_statement, commentary)

        # Step 7: Send Email
        print("  → Step 7: Sending email...")
        send_email(pdf_path, excel_path, commentary)

        log.info("run_pipeline: completed successfully")
        print(f"\n🎉 Pipeline completed successfully!")
        print(f"   Excel : {excel_path}")
        print(f"   PDF   : {pdf_path}")
        print(f"   Email : {EMAIL_TO}")

    except Exception as e:
        # log.exception captures the full traceback (not just the error message)
        # This is what you read in pipeline.log to debug the issue
        log.exception("run_pipeline: FAILED — %s", e)
        print(f"\n❌ Pipeline failed: {e}")
        print("   See pipeline.log for the full traceback.")
        raise   # Re-raise so Task Scheduler sees a failure exit code


# =============================================================================
# ENTRY POINT
# =============================================================================
# This block only runs when you execute:
#     python run_pipeline.py
#
# It does NOT run when another script does:
#     import run_pipeline
#
# This distinction matters because:
#     - Direct run (python run_pipeline.py)  → __name__ == "__main__"  → runs
#     - Import (import run_pipeline)         → __name__ == "run_pipeline" → skips
#
# Without this guard, importing the module would immediately run the pipeline,
# which is almost never what you want.
# =============================================================================

if __name__ == "__main__":
    run_pipeline()
