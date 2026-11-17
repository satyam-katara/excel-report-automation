
import logging
import os
from pathlib import Path
import subprocess
import sys
import traceback
from datetime import datetime

import pandas as pd

PROJECT_DIR = Path(__file__).resolve().parent
DATA_PATH = PROJECT_DIR / "Data" / "Sample - Superstore.csv"
PYTHON_PATH = Path(sys.executable)
MAIN_SCRIPT = PROJECT_DIR / "src" / "main.py"

sys.path.insert(0, str(PROJECT_DIR / "src"))
from logger import setup_logger  # noqa: E402


def generate_monthly_report():
    logger, log_file = setup_logger()
    logger.info("MONTHLY MIS AUTOMATION started")
    logger.info("Project directory: %s", PROJECT_DIR)
    logger.info("Python executable: %s", PYTHON_PATH)

    if not DATA_PATH.exists():
        raise FileNotFoundError(f"Dataset not found: {DATA_PATH}")

    logger.info("Reading source dates to identify the latest reporting month")

    df = pd.read_csv(
        DATA_PATH,
        encoding="cp1252",
        usecols=["Order Date"],
    )

    order_dates = pd.to_datetime(
        df["Order Date"],
        format="mixed",
        errors="coerce",
    )

    if order_dates.isna().all():
        raise ValueError("No valid Order Dates found.")

    selected_month = order_dates.max().strftime("%Y-%m")

    logger.info("Latest available reporting month selected: %s", selected_month)

    if not MAIN_SCRIPT.exists():
        raise FileNotFoundError(f"Main script not found: {MAIN_SCRIPT}")

    # Share the same log file with the child process.
    os.environ["MIS_REPORT_LOG_FILE"] = str(log_file)

    result = subprocess.run(
        [str(PYTHON_PATH), str(MAIN_SCRIPT), "--month", selected_month],
        cwd=PROJECT_DIR,
        env=os.environ.copy(),
        text=True,
    )

    if result.returncode != 0:
        raise RuntimeError(
            f"Monthly MIS report generation failed; "
            f"src/main.py exit code: {result.returncode}. "
            f"See log: {log_file}"
        )

    logger.info("Monthly automation completed successfully")
    logger.info("Selected reporting month: %s", selected_month)
    logger.info("Log file: %s", log_file)

    return selected_month


if __name__ == "__main__":
    try:
        generate_monthly_report()

    except Exception as error:
        logger = logging.getLogger("mis_report")

        if not logger.handlers:
            logger, log_file = setup_logger()

        logger.exception(
            "Monthly MIS report generation failed: %s",
            error,
        )

        timestamp = datetime.now().strftime("%Y-%m-%d_%H-%M-%S")

        logs_dir = PROJECT_DIR / "logs"
        logs_dir.mkdir(parents=True, exist_ok=True)

        alert_file = logs_dir / f"ALERT_{timestamp}.txt"

        active_log = os.environ.get("MIS_REPORT_LOG_FILE")
        log_excerpt = ""

        if active_log and Path(active_log).exists():
            log_excerpt = (
                "\n\nRun log (includes child-process traceback, if any):\n"
            )
            log_excerpt += Path(active_log).read_text(
                encoding="utf-8",
                errors="replace",
            )

        alert_file.write_text(
            f"Time: {datetime.now():%Y-%m-%d %H:%M:%S}\n"
            f"Error: {error}\n\n"
            f"Runner traceback:\n{traceback.format_exc()}"
            f"{log_excerpt}",
            encoding="utf-8",
        )

        print(f"\nALERT written to: {alert_file}")

        sys.exit(1)
