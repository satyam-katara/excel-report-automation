import logging
import os
from datetime import datetime
from pathlib import Path

PROJECT_DIR = Path(__file__).resolve().parent.parent
LOGS_DIR = PROJECT_DIR / "logs"


def setup_logger(name="mis_report", log_file=None):
    """Create a dated logger that writes to both a file and the console.

    A parent process can set MIS_REPORT_LOG_FILE so subprocesses append to
    the same run log instead of creating separate files.
    """
    LOGS_DIR.mkdir(parents=True, exist_ok=True)

    configured_path = log_file or os.environ.get("MIS_REPORT_LOG_FILE")
    if configured_path:
        log_path = Path(configured_path)
        log_path.parent.mkdir(parents=True, exist_ok=True)
    else:
        timestamp = datetime.now().strftime("%Y-%m-%d_%H-%M-%S")
        log_path = LOGS_DIR / f"mis_report_{timestamp}.log"

    logger = logging.getLogger(name)
    logger.setLevel(logging.INFO)
    logger.propagate = False

    # Close existing handlers before replacing them (important for repeated runs).
    for handler in logger.handlers[:]:
        logger.removeHandler(handler)
        handler.close()

    formatter = logging.Formatter(
        "%(asctime)s | %(levelname)s | %(message)s",
        datefmt="%Y-%m-%d %H:%M:%S",
    )

    file_handler = logging.FileHandler(log_path, encoding="utf-8")
    file_handler.setFormatter(formatter)
    logger.addHandler(file_handler)

    console_handler = logging.StreamHandler()
    console_handler.setFormatter(formatter)
    logger.addHandler(console_handler)

    return logger, log_path
