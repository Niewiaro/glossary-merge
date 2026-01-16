import pandas as pd
from pathlib import Path
from dataclasses import dataclass, field
import time
import logging
from datetime import timedelta
from functools import wraps


# --- CONFIG ---
@dataclass(frozen=True)
class Config:
    XLSX_PATH: Path = Path(r"glossary.xlsx")
    SUPPORTED_EXTENSIONS: tuple[str, ...] = (
        ".xlsx",
        ".xls",
        ".xlsm",
    )
    MAIN_SHEET_NAME: str = "Glossary"


# -- LOGGING ---
logging.basicConfig(
    format="%(asctime)s - %(levelname)s - %(message)s",
    level=logging.INFO,
    datefmt="%Y-%m-%d %H:%M:%S",
)
logger = logging.getLogger(__name__)
logger.setLevel(logging.INFO)


# --- DECORATOR ---
def time_it(func):
    @wraps(func)
    def wrapper(*args, **kwargs):
        start_time = time.perf_counter()
        logger.info(f">>> Start: {func.__name__}")

        result = func(*args, **kwargs)

        end_time = time.perf_counter()
        duration = end_time - start_time
        human_duration = (
            f"{duration:.2f}s"
            if duration < 60
            else str(timedelta(seconds=int(duration)))
        )

        logger.info(f"<<< End: {func.__name__} (Time: {human_duration})")
        return result

    return wrapper


@time_it
def main() -> None:
    config = Config()
    logger.info(f"Reading file: {config.XLSX_PATH.name}")

    with pd.ExcelFile(config.XLSX_PATH) as xls:
        raw_sheets = {name: xls.parse(name) for name in xls.sheet_names}

    if not raw_sheets:
        logger.warning("No sheets found in the Excel file.")
        return

    report = [f"Loaded {len(raw_sheets)} sheets:"]
    for i, (name, df) in enumerate(raw_sheets.items(), 1):
        report.append(f"\t{i}. {name:.<25}: {len(df):>5} rows")

    logger.info("\n".join(report))


if __name__ == "__main__":
    main()
