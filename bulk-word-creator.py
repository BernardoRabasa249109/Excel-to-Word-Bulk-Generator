from pathlib import Path
import logging

import pandas as pd
from docxtpl import DocxTemplate


# -----------------------------
# Configuration
# -----------------------------
BASE_DIR = Path(__file__).resolve().parent if "__file__" in globals() else Path.cwd()
TEMPLATE_PATH = BASE_DIR / "vendor-contract.docx"
EXCEL_PATH = BASE_DIR / "contracts-list.xlsx"
OUTPUT_DIR = BASE_DIR / "output"
SHEET_NAME = "Sheet1"
DATE_COLUMNS = ["TODAY", "TODAY_IN_ONE_WEEK"]


# -----------------------------
# Setup logging
# -----------------------------
logging.basicConfig(
    level=logging.INFO,
    format="%(levelname)s: %(message)s"
)


# -----------------------------
# Helpers
# -----------------------------
def validate_paths():
    if not TEMPLATE_PATH.exists():
        raise FileNotFoundError(f"Template not found: {TEMPLATE_PATH}")
    if not EXCEL_PATH.exists():
        raise FileNotFoundError(f"Excel file not found: {EXCEL_PATH}")
    OUTPUT_DIR.mkdir(parents=True, exist_ok=True)


def load_excel_data() -> pd.DataFrame:
    df = pd.read_excel(EXCEL_PATH, sheet_name=SHEET_NAME)

    # Normalize date columns
    for col in DATE_COLUMNS:
        if col in df.columns:
            df[col] = pd.to_datetime(df[col], errors="coerce").dt.date
        else:
            logging.warning(f"Missing column: {col}")

    return df


def sanitize_filename(value: str) -> str:
    """Remove characters that are invalid in filenames."""
    return "".join(c for c in value if c.isalnum() or c in (" ", "-", "_")).rstrip()


def generate_documents(df: pd.DataFrame):
    for idx, record in enumerate(df.to_dict(orient="records"), start=1):
        try:
            vendor = record.get("VENDOR", f"vendor_{idx}")
            vendor_safe = sanitize_filename(str(vendor))

            doc = DocxTemplate(TEMPLATE_PATH)
            doc.render(record)

            output_path = OUTPUT_DIR / f"{vendor_safe}-contract.docx"
            doc.save(output_path)

            logging.info(f"Generated: {output_path.name}")

        except Exception as exc:
            logging.error(f"Row {idx} failed: {exc}")


# -----------------------------
# Main
# -----------------------------
def main():
    validate_paths()
    df = load_excel_data()
    generate_documents(df)
    logging.info("Document generation complete.")


if __name__ == "__main__":
    main()
