"""Logger setup for the application."""
import logging
import sys
from pathlib import Path
from datetime import datetime


def setup_logger(log_dir: Path | None = None, session_ts: str | None = None) -> logging.Logger:
    """Configure and return the application logger."""
    logger = logging.getLogger("travel_expense")
    logger.setLevel(logging.DEBUG)

    if logger.handlers:
        return logger

    formatter = logging.Formatter(
        fmt="%(asctime)s [%(levelname)s] %(message)s",
        datefmt="%Y-%m-%d %H:%M:%S",
    )

    # Console handler
    ch = logging.StreamHandler(sys.stdout)
    ch.setLevel(logging.INFO)
    ch.setFormatter(formatter)
    logger.addHandler(ch)

    # File handler
    if log_dir is not None:
        log_dir = Path(log_dir)
        log_dir.mkdir(parents=True, exist_ok=True)
        ts = session_ts or datetime.now().strftime("%Y%m%d_%H%M%S")
        log_file = log_dir / f"session_{ts}.log"
        fh = logging.FileHandler(log_file, encoding="utf-8")
        fh.setLevel(logging.DEBUG)
        fh.setFormatter(formatter)
        logger.addHandler(fh)

    return logger


def get_logger() -> logging.Logger:
    """Return the application logger."""
    return logging.getLogger("travel_expense")
