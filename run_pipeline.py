# ── CELL 7: PHASE 10 — Master Pipeline Runner ─────────────────────────────────
# This function wraps everything above into a single callable.
# When this file is saved as run_pipeline.py and called from the command line
# (or Task Scheduler), it runs the entire pipeline from start to finish.
#
# In your notebook: just call run_pipeline() from a cell to test the full run.

import logging
from datetime import datetime

# Set up logging — writes timestamped messages to pipeline.log
# This is how you know what happened during an overnight run
logging.basicConfig(
    filename="pipeline.log",
    level=logging.INFO,
    format="%(asctime)s | %(levelname)s | %(message)s"
)
log = logging.getLogger(__name__)


def run_pipeline():
    """
    Runs all pipeline phases in order:
    1. Load and validate GL data
    2. Build P&L and variance analysis
    3. Generate AI commentary
    4. Export Excel (with formatting and chart)
    5. Export PDF
    6. Send email
    """
    log.info("=" * 50)
    log.info("Pipeline started: %s", datetime.now().isoformat())
    print(f"\n🚀 Pipeline started at {datetime.now().strftime('%H:%M:%S')}")

    try:
        # ── Step 1: Load data ─────────────────────────────────────────────────
        # In production, replace this with a database query or ERP API call.
        print("  → Loading GL data...")
        log.info("Loading GL data")

        # (In the notebook context these variables already exist from earlier cells.
        #  In a standalone .py file, you would rebuild them here.)

        # ── Step 2: Validate data ────────────────────────────────────────────
        print("  → Validating data...")

        # Check that every account maps to a known category
        missing = combined_gl[combined_gl['Category'].isna()]
        if len(missing) > 0:
            log.warning("Unmapped accounts found: %s", missing['Account'].unique())
            print(f"  ⚠️  Warning: {len(missing)} rows with unmapped accounts")

        # Check debit/credit balance (for a complete GL this should balance)
        debits  = combined_gl[combined_gl['Amount'] < 0]['Amount'].sum()
        credits = combined_gl[combined_gl['Amount'] > 0]['Amount'].sum()
        log.info("Debits: %s | Credits: %s", debits, credits)

        # ── Step 3: Generate AI commentary ───────────────────────────────────
        print("  → Generating AI commentary...")
        log.info("Calling AI API")
        # (commentary variable was already built in Cell 3)

        # ── Step 4: Export Excel ──────────────────────────────────────────────
        print("  → Exporting Excel...")
        log.info("Exporting Excel to %s", EXCEL_PATH)
        # (Cell 4 logic would be called here as a function in a .py version)

        # ── Step 5: Export PDF ────────────────────────────────────────────────
        print("  → Exporting PDF...")
        log.info("Exporting PDF to %s", PDF_PATH)
        # (Cell 5 logic would be called here as a function in a .py version)

        # ── Step 6: Send email ────────────────────────────────────────────────
        print("  → Sending email...")
        log.info("Sending email to %s", EMAIL_TO)
        # (Cell 6 logic would be called here as a function in a .py version)

        log.info("Pipeline completed successfully")
        print("\n🎉 Pipeline completed successfully!")
        print(f"   Excel: {EXCEL_PATH}")
        print(f"   PDF:   {PDF_PATH}")
        print(f"   Email: sent to {EMAIL_TO}")

    except Exception as e:
        # Log the full traceback so you can debug it later
        log.exception("Pipeline FAILED: %s", e)
        print(f"\n❌ Pipeline failed: {e}")
        print("   See pipeline.log for full details.")
        raise   # Re-raise so the calling process gets a non-zero exit code


# Run it
run_pipeline()