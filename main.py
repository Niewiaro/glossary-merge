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
    FINAL_SHEET_NAME: str = "Glossary"
    REQUIRED_COLS: tuple[str, str] = ("Polish", "English")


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


# --- LOGIC MODULES ---
def normalize_text(series: pd.Series) -> pd.Series:
    return (
        series.astype(str)
        .str.strip()
        .str.replace(r"\s+", " ", regex=True)
        # .str.lower()
    )


def process_single_sheet(
    df: pd.DataFrame, sheet_name: str, required_cols: tuple[str, ...]
) -> dict[str, str]:
    if not set(required_cols).issubset(df.columns):
        logging.warning(
            f"Sheet '{sheet_name}' skipped - missing columns: {required_cols}"
        )
        return {}

    temp_df = df.copy()
    temp_df[required_cols[0]] = normalize_text(temp_df[required_cols[0]])

    # Remove rows with empty keys
    temp_df = temp_df[temp_df[required_cols[0]].str.len() > 0]

    agg = temp_df.groupby(required_cols[0])[required_cols[1]].apply(
        lambda s: " | ".join(
            sorted({str(x).strip() for x in s if pd.notna(x) and str(x).strip() != ""})
        )
    )

    return agg.to_dict()


def merge_all_sheets(
    sheet_maps: dict[str, dict[str, str]], main_column: str
) -> pd.DataFrame:
    all_phrases: set[str] = {phrase for m in sheet_maps.values() for phrase in m.keys()}

    result = pd.DataFrame(sorted(all_phrases), columns=[main_column])

    for sheet_name, mapping in sorted(sheet_maps.items()):
        result[sheet_name] = result[main_column].map(mapping).fillna("-")

    translations_only = result.drop(columns=[main_column])

    result["count"] = (translations_only != "-").sum(axis=1)

    def get_consensus(row):
        valid_translations = [t for t in row if t != "-"]
        unique_translations = set(valid_translations)

        return list(unique_translations)[0] if len(unique_translations) == 1 else "-"

    result["consensus"] = result.drop(columns=[main_column, "count"]).apply(
        get_consensus, axis=1
    )

    cols = [main_column, "count", "consensus"] + [
        c for c in result.columns if c not in [main_column, "count", "consensus"]
    ]
    result = result[cols]

    return result


def save_to_existing_file(df: pd.DataFrame, config: Config, sheet_name: str) -> None:
    with pd.ExcelWriter(
        config.XLSX_PATH, engine="openpyxl", mode="a", if_sheet_exists="replace"
    ) as writer:
        df.to_excel(writer, sheet_name=sheet_name, index=False)


@time_it
def main() -> None:
    config = Config()
    logger.info(f"Reading file: {config.XLSX_PATH.name}")

    # 1. Read sheets
    with pd.ExcelFile(config.XLSX_PATH) as xls:
        raw_sheets = {name: xls.parse(name) for name in xls.sheet_names}

    if not raw_sheets:
        logger.warning("No sheets found in the Excel file.")
        return

    report = [f"Loaded {len(raw_sheets)} sheets:"]
    for i, (name, df) in enumerate(raw_sheets.items(), 1):
        report.append(f"\t{i}. {name:.<25}: {len(df):>5} rows")

    logger.info("\n".join(report))

    # 2. Get sheet maps
    sheet_maps = {}
    for name, df in raw_sheets.items():
        processed_map = process_single_sheet(df, name, config.REQUIRED_COLS)
        if processed_map:
            sheet_maps[name] = processed_map

            merged_count = len(df) - len(processed_map)
            if merged_count > 0:
                logger.info(f"Sheet '{name}': {merged_count} rows merged")

    if not sheet_maps:
        logger.warning("No valid sheets processed.")
        return

    # 3. Merge maps
    final_df = merge_all_sheets(sheet_maps, config.REQUIRED_COLS[0])

    # 4. Save to file
    save_to_existing_file(final_df, config, config.FINAL_SHEET_NAME)
    logger.info(
        f"Final sheet '{config.FINAL_SHEET_NAME}' saved with {len(final_df)} rows."
    )


if __name__ == "__main__":
    main()
