import argparse
import logging
import sys
import time
from pathlib import Path

from data_loader import load_data
from data_cleaning import clean_data
from report_metrics import (
    calculate_kpis,
    category_analysis,
    subcategory_analysis,
    region_analysis,
    state_analysis,
    monthly_analysis,
    yearly_analysis,
)
from excel_formatter import export_report
from logger import setup_logger

PROJECT_DIR = Path(__file__).resolve().parent.parent
DATA_PATH = PROJECT_DIR / "Data" / "Sample - Superstore.csv"
REPORT_DIR = PROJECT_DIR / "reports"


def generate_mis_report(selected_month):
    logger, log_file = setup_logger()
    start_time = time.perf_counter()
    logger.info("SUPERSTORE MIS AUTOMATION started for month %s", selected_month)

    logger.info("Step 1: Loading dataset...")
    df = load_data(DATA_PATH)

    logger.info("Step 2: Validating and transforming data...")
    cleaned_df = clean_data(df)

    logger.info("Step 3: Calculating business metrics...")
    kpis = calculate_kpis(cleaned_df)
    category_report = category_analysis(cleaned_df)
    subcategory_report = subcategory_analysis(cleaned_df)
    region_report = region_analysis(cleaned_df)
    state_report = state_analysis(cleaned_df)
    monthly_report = monthly_analysis(cleaned_df)
    yearly_report = yearly_analysis(cleaned_df)

    logger.info("Step 4: Generating Excel report...")
    output_path = REPORT_DIR / f"Superstore_MIS_{selected_month}.xlsx"
    export_report(
        df=cleaned_df,
        kpis=kpis,
        category_report=category_report,
        subcategory_report=subcategory_report,
        region_report=region_report,
        state_report=state_report,
        monthly_report=monthly_report,
        yearly_report=yearly_report,
        output_path=output_path,
        selected_month=selected_month,
    )

    elapsed = time.perf_counter() - start_time
    logger.info("AUTOMATION COMPLETED SUCCESSFULLY!")
    logger.info("Report: %s", output_path)
    logger.info("Total runtime: %.2f seconds", elapsed)
    logger.info("Log file: %s", log_file)
    return output_path


if __name__ == "__main__":
    parser = argparse.ArgumentParser(
        description="Superstore Monthly MIS Automation"
    )
    parser.add_argument(
        "--month",
        required=True,
        help="Reporting month in YYYY-MM format",
    )
    args = parser.parse_args()

    try:
        generate_mis_report(args.month)
    except Exception:
        logger = logging.getLogger("mis_report")
        logger.exception("MIS report generation failed")
        raise
