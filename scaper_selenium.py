import json
import re
import urllib.request
import urllib.parse
import logging
from pathlib import Path

import pandas as pd


logging.basicConfig(level=logging.INFO, format="%(message)s")

BASE_URL = "https://cdscoonline.gov.in"
ENDPOINT = "/CDSCO/loadDrugApprovals"
OUTPUT_EXCEL = "CDSCO_Approvals.xlsx"
OUTPUT_CSV = "CDSCO_Approvals.csv"

INVALID_EXCEL_CHARS_RE = re.compile(r"[\x00-\x08\x0B-\x0C\x0E-\x1F]")


def sanitize_text(value) -> str:
    if value is None:
        return ""
    if not isinstance(value, str):
        value = str(value)
    return INVALID_EXCEL_CHARS_RE.sub("", value).strip()


def fetch_approvals(search_text: str = "", year: str = "", month: str = "") -> list[dict]:
    params = {
        "searchText": search_text,
        "year": year,
        "month": month,
    }
    url = f"{BASE_URL}{ENDPOINT}?{urllib.parse.urlencode(params)}"
    headers = {
        "User-Agent": "Mozilla/5.0",
        "Accept": "application/json",
    }

    request = urllib.request.Request(url, headers=headers)
    with urllib.request.urlopen(request, timeout=60) as response:
        text = response.read().decode("utf-8", errors="replace")

    try:
        payload = json.loads(text)
    except json.JSONDecodeError as exc:
        logging.error("Failed to parse JSON from endpoint: %s", exc)
        raise

    if isinstance(payload, str):
        payload = json.loads(payload)

    return payload.get("aaData", [])


def prepare_dataframe(records: list[dict]) -> pd.DataFrame:
    cleaned = []
    for item in records:
        cleaned.append(
            {
                "Drug Name": sanitize_text(item.get("str_drug_name", "")),
                "Trade/Commercial Name": sanitize_text(item.get("str_pct_name", "")),
                "Composition": sanitize_text(item.get("str_composition", "")),
                "Dosage": sanitize_text(item.get("str_dosage", "")),
                "Indication": sanitize_text(item.get("str_indication", "")),
                "Manufacturer Name": sanitize_text(item.get("str_man_unit_name", "")),
                "Address": sanitize_text(item.get("str_address", "")),
                "Manufacturing Site Address": sanitize_text(item.get("manuf_addr", "")),
                "Type/Applied For": sanitize_text(item.get("str_applied_for", "")),
                "Approval Date": sanitize_text(item.get("dt_closure_dt", "")),
                "Approval Timestamp": sanitize_text(item.get("dt_closure_date", "")),
                "Form ID": item.get("num_form_id"),
                "Division ID": item.get("num_division_id"),
                "Purpose ID": item.get("num_purpose"),
            }
        )

    df = pd.DataFrame(cleaned)

    if not df.empty and "Approval Timestamp" in df.columns:
        df["Approval Timestamp"] = pd.to_datetime(
            df["Approval Timestamp"], errors="coerce"
        )
        df.sort_values(by=["Approval Timestamp", "Drug Name"], ascending=[False, True], inplace=True)

    return df


def save_outputs(df: pd.DataFrame) -> None:
    output_dir = Path.cwd()
    excel_path = output_dir / OUTPUT_EXCEL
    csv_path = output_dir / OUTPUT_CSV

    df.to_csv(csv_path, index=False)
    logging.info("Saved CSV: %s", csv_path)

    try:
        with pd.ExcelWriter(excel_path, engine="openpyxl") as writer:
            df.to_excel(writer, index=False, sheet_name="CDSCO Approvals")
            worksheet = writer.sheets["CDSCO Approvals"]

            for idx, column in enumerate(df.columns, start=1):
                max_length = max(
                    max((len(str(value)) for value in df[column]), default=0),
                    len(column),
                )
                adjusted_width = min(max_length + 2, 60)
                worksheet.column_dimensions[worksheet.cell(row=1, column=idx).column_letter].width = adjusted_width

            try:
                from openpyxl.styles import Font

                bold_font = Font(bold=True)
                for cell in worksheet[1]:
                    cell.font = bold_font
            except Exception:
                pass

        logging.info("Saved Excel: %s", excel_path)
    except Exception as exc:
        logging.warning("Could not save formatted Excel file: %s", exc)
        df.to_excel(excel_path, index=False)
        logging.info("Saved Excel without formatting: %s", excel_path)


def main() -> None:
    logging.info("Fetching CDSCO approved drugs...")
    records = fetch_approvals()
    logging.info("Total records fetched: %d", len(records))

    df = prepare_dataframe(records)
    logging.info("Preparing DataFrame with %d rows", len(df))

    save_outputs(df)
    logging.info("Done.")


if __name__ == "__main__":
    main()
