"""
Data Cleaning Pipeline
Author: Sivakumar S

Takes a messy customer CSV and produces:
  1. clean_customers.xlsx  - Clean Data sheet + Issues sheet + Cleaning Report sheet
  2. clean_customers.csv   - clean data, ready for import into any system

Cleaning steps:
  - trim spaces and fix name capitalisation
  - remove exact duplicate rows
  - standardise city names (Madras -> Chennai, Kovai -> Coimbatore)
  - normalise Indian phone numbers to 10 digits, flag invalid ones
  - lowercase + validate emails
  - parse many date formats into one (YYYY-MM-DD)
  - strip currency symbols/commas from amounts, flag negatives/missing

Usage:
    python src/clean_data.py <input.csv> <output_folder>
"""
import re
import sys
from pathlib import Path
import pandas as pd
from openpyxl import load_workbook
from openpyxl.styles import Font, PatternFill

CITY_MAP = {"madras": "Chennai", "chennai": "Chennai", "kovai": "Coimbatore",
            "coimbatore": "Coimbatore", "madurai": "Madurai"}
DATE_FORMATS = ["%Y-%m-%d", "%d/%m/%Y", "%d-%m-%Y", "%Y/%m/%d", "%d %b %Y"]
EMAIL_RE = re.compile(r"^[\w.+-]+@[\w-]+\.[\w.]+$")


def clean_phone(v):
    digits = re.sub(r"\D", "", str(v))
    if digits.startswith("91") and len(digits) == 12:
        digits = digits[2:]
    digits = digits.lstrip("0")
    return digits if len(digits) == 10 and digits[0] in "6789" else None


def clean_email(v):
    v = str(v).strip().lower()
    return v if EMAIL_RE.match(v) else None


def clean_date(v):
    v = str(v).strip()
    for fmt in DATE_FORMATS:
        try:
            return pd.to_datetime(v, format=fmt).date()
        except ValueError:
            continue
    return None


def clean_amount(v):
    v = re.sub(r"(?i)rs\.?|inr|₹|,|\s", "", str(v))
    try:
        amt = float(v)
        return amt if amt >= 0 else None
    except ValueError:
        return None


def clean(input_csv, out_dir):
    raw = pd.read_csv(input_csv, dtype=str, keep_default_na=False)
    report = [("Rows in input", len(raw))]

    df = raw.drop_duplicates().copy()
    report.append(("Duplicate rows removed", len(raw) - len(df)))

    df["Name"] = df["Name"].str.strip().str.replace(r"\s+", " ", regex=True).str.title()
    df["City"] = df["City"].str.strip().str.lower().map(CITY_MAP).fillna("Unknown")
    df["Phone"] = df["Phone"].apply(clean_phone)
    df["Email"] = df["Email"].apply(clean_email)
    df["Join Date"] = df["Join Date"].apply(clean_date)
    df["Purchase Amount"] = df["Purchase Amount"].apply(clean_amount)

    issues = []
    for col in ["Phone", "Email", "Join Date", "Purchase Amount"]:
        bad = df[df[col].isna()]
        report.append((f"Invalid / missing {col}", len(bad)))
        for _, r in bad.iterrows():
            issues.append({"Customer ID": r["Customer ID"], "Name": r["Name"], "Field": col,
                           "Original Value": raw.loc[r.name, col]})
    report.append(("Rows in clean output", len(df)))
    report.append(("Rows with at least one issue", df.isna().any(axis=1).sum()))

    out = Path(out_dir)
    df.to_csv(out / "clean_customers.csv", index=False)
    xlsx = out / "clean_customers.xlsx"
    with pd.ExcelWriter(xlsx, engine="openpyxl") as w:
        df.to_excel(w, sheet_name="Clean Data", index=False)
        pd.DataFrame(issues).to_excel(w, sheet_name="Issues", index=False)
        pd.DataFrame(report, columns=["Check", "Count"]).to_excel(w, sheet_name="Cleaning Report", index=False)

    wb = load_workbook(xlsx)
    yellow = PatternFill("solid", fgColor="FFF2CC")
    for ws in wb.worksheets:
        for c in ws[1]:
            c.font = Font(bold=True, color="FFFFFF")
            c.fill = PatternFill("solid", fgColor="1F4E79")
        for col in ws.columns:
            ws.column_dimensions[col[0].column_letter].width = max(14, max(len(str(c.value or "")) for c in col) + 2)
        ws.freeze_panes = "A2"
    ws = wb["Clean Data"]
    for row in ws.iter_rows(min_row=2):
        for c in row:
            if c.value is None:
                c.fill = yellow  # highlight cells that need attention
    wb.save(xlsx)

    for k, v in report:
        print(f"{k:<32}: {v}")
    print(f"Saved -> {xlsx} and clean_customers.csv")


if __name__ == "__main__":
    if len(sys.argv) != 3:
        print("Usage: python src/clean_data.py <input.csv> <output_folder>")
        sys.exit(1)
    clean(sys.argv[1], sys.argv[2])
