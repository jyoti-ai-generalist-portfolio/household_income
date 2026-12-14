import hashlib
import json
import re
from pathlib import Path
import gspread
from gspread.exceptions import WorksheetNotFound
import pandas as pd
import pdfplumber
import io
import msoffcrypto

BASE_DIR = Path(__file__).parent
STATEMENTS_DIR = BASE_DIR / "statements"
CONFIG_FILE = BASE_DIR / "rules_config.json"

LEDGER_COLS = [
    "Year_Month",
    "Date",
    "Bank_Account",
    "Account_Number",
    "Category",
    "Sub_Category",
    "Description",
    "Amount",
    "Txn_Hash",
    "Source_File",
]



def load_config() -> dict:
  with open(CONFIG_FILE, "r", encoding="utf-8") as f:
    return json.load(f)


def connect_sheet(gs_cfg: dict) -> gspread.Spreadsheet:
  creds_path = BASE_DIR / gs_cfg["credentials_file"]
  gc = gspread.service_account(filename=str(creds_path))
  return gc.open_by_key(gs_cfg["spreadsheet_id"])


def get_or_create_worksheet(
    spreadsheet: gspread.Spreadsheet, title: str, rows: int = 1000, cols: int = 20
) -> gspread.Worksheet:
  try:
    return spreadsheet.worksheet(title)
  except WorksheetNotFound:
    return spreadsheet.add_worksheet(title=title, rows=rows, cols=cols)

import openpyxl


def load_excel_unmerged(file_or_stream, password: str = "") -> pd.DataFrame:
  """Opens an .xlsx file/stream, unmerges all cell ranges, and fills merged values."""
  if password:
    decrypted_stream = io.BytesIO()
    if hasattr(file_or_stream, "seek"):
      file_or_stream.seek(0)
      office_file = msoffcrypto.OfficeFile(file_or_stream)
    else:
      with open(file_or_stream, "rb") as enc_file:
        office_file = msoffcrypto.OfficeFile(enc_file)
    office_file.load_key(password=password)
    office_file.decrypt(decrypted_stream)
    decrypted_stream.seek(0)
    wb = openpyxl.load_workbook(decrypted_stream, data_only=True)
  else:
    wb = openpyxl.load_workbook(file_or_stream, data_only=True)

  ws = wb.active

  # Copy anchor value to all cells in each merged range before unmerging
  for merged_range in list(ws.merged_cells.ranges):
    min_col, min_row, max_col, max_row = merged_range.bounds
    anchor_val = ws.cell(row=min_row, column=min_col).value
    ws.unmerge_cells(str(merged_range))
    for r in range(min_row, max_row + 1):
      for c in range(min_col, max_col + 1):
        ws.cell(row=r, column=c, value=anchor_val)

  rows = list(ws.iter_rows(values_only=True))
  wb.close()
  return pd.DataFrame(rows)

  
def find_header_row(df_raw: pd.DataFrame, target_cols: list[str]) -> int:
  target_set = {c.strip().lower() for c in target_cols}
  for idx, row in df_raw.head(30).iterrows():
    row_vals = {str(v).strip().lower() for v in row.values if pd.notna(v)}
    if len(target_set.intersection(row_vals)) >= 2:
      return int(idx)
  return 0


def extract_pdf_tables(pdf_path: Path) -> pd.DataFrame:
  all_rows = []
  with pdfplumber.open(pdf_path) as pdf:
    for page in pdf.pages:
      for table in page.extract_tables():
        all_rows.extend(table)
  return pd.DataFrame(all_rows)

def extract_account_number(
    raw_df: pd.DataFrame,
    parsed_table_df: pd.DataFrame,
    bank_cfg: dict,
) -> str:
  """Extracts account number from a table column or from top header rows via regex."""
  acct_col = (bank_cfg.get("account_col") or "").strip()
  if acct_col and acct_col in parsed_table_df.columns:
    vals = (
        parsed_table_df[acct_col]
        .dropna()
        .astype(str)
        .str.strip()
        .replace("", pd.NA)
        .dropna()
    )
    if not vals.empty:
      return str(vals.iloc[0])

  pattern = bank_cfg.get("account_regex") or r"(?:Account\s*(?:No\.?|Number)|A/c\s*No\.?)\s*[:\-]?\s*([X*0-9A-Za-z]{4,20})"
  for _, row in raw_df.head(25).iterrows():
    line = " ".join(str(v).strip() for v in row.values if pd.notna(v) and str(v).strip())
    match = re.search(pattern, line, flags=re.IGNORECASE)
    if match:
      return match.group(1).strip()

  return "UNKNOWN_ACCT"


def parse_statement(
    file_path: Path, bank_name: str, bank_cfg: dict
) -> pd.DataFrame:
  ext = file_path.suffix.lower()
  expected_cols = [
      bank_cfg["date_col"],
      bank_cfg["desc_col"],
      bank_cfg["credit_col"],
  ]

  password = bank_cfg.get("password") or ""

  if ext == ".csv":
    raw_df = pd.read_csv(file_path, header=None, dtype=str)
  elif ext == ".xlsx":
    raw_df = load_excel_unmerged(file_path, password=password)
  elif ext == ".xls":
    # Legacy .xls binary files aren't supported by openpyxl; decrypt if password-protected
    if password:
      decrypted_stream = io.BytesIO()
      with open(file_path, "rb") as enc_file:
        office_file = msoffcrypto.OfficeFile(enc_file)
        office_file.load_key(password=password)
        office_file.decrypt(decrypted_stream)
      decrypted_stream.seek(0)
      raw_df = pd.read_excel(decrypted_stream, header=None, dtype=str, engine="xlrd")
    else:
      raw_df = pd.read_excel(file_path, header=None, dtype=str, engine="xlrd")
  elif ext == ".pdf":
    raw_df = extract_pdf_tables(file_path)
    

  if raw_df.empty:
    return pd.DataFrame()

  header_idx = find_header_row(raw_df, expected_cols)
  df = raw_df.iloc[header_idx + 1 :].copy()
  df.columns = [str(c).strip() for c in raw_df.iloc[header_idx]]

  date_col = bank_cfg["date_col"]
  desc_col = bank_cfg["desc_col"]
  cred_col = bank_cfg["credit_col"]

  if not all(col in df.columns for col in [date_col, desc_col, cred_col]):
    print(f"[WARNING] Column mismatch in {file_path.name}. Found: {df.columns.tolist()}")
    return pd.DataFrame()

  clean = pd.DataFrame()
  account_number = extract_account_number(raw_df, df, bank_cfg)
  clean["Bank_Account"] = bank_name
  clean["Account_Number"] = account_number
  clean["Date"] = pd.to_datetime(
      df[date_col].astype(str).str.strip(),
      format=bank_cfg.get("date_format"),
      errors="coerce",
  )
  clean["Description"] = (
      df[desc_col].fillna("").astype(str).str.replace(r"\s+", " ", regex=True).str.strip()
  )

  amt_str = df[cred_col].fillna("0").astype(str).str.replace(r"[^\d.-]", "", regex=True)
  clean["Amount"] = pd.to_numeric(amt_str, errors="coerce").fillna(0.0)
  clean["Bank_Account"] = bank_name

  clean = clean[(clean["Date"].notna()) & (clean["Amount"] > 0)].copy()
  clean["Year_Month"] = clean["Date"].dt.to_period("M").astype(str)
  clean["Date"] = clean["Date"].dt.strftime("%Y-%m-%d")

  return clean[["Year_Month", "Date", "Bank_Account", "Description", "Amount"]]


def categorize_row(description: str, rules: list[dict]) -> tuple[str, str]:
  for rule in rules:
    if re.search(rule["pattern"], description):
      return rule["category"], rule["sub_category"]
  return "Uncategorized", "Needs Review"


def generate_hashes(df: pd.DataFrame) -> pd.Series:
  base_key = (
      df["Bank_Account"]
      + "|"
      + df["Account_Number"]
      + "|"
      + df["Date"]
      + "|"
      + df["Description"].str.lower()
      + "|"
      + df["Amount"].map(lambda x: f"{x:.2f}")
  )
  seq = base_key.groupby(base_key).cumcount().astype(str)
  full_key = base_key + "|" + seq
  return full_key.map(lambda s: hashlib.sha256(s.encode("utf-8")).hexdigest()[:16])


def write_df_to_worksheet(ws: gspread.Worksheet, df: pd.DataFrame):
  """Clears worksheet and writes headers + rows in a single batch API call."""
  ws.clear()
  df_clean = df.fillna("")
  payload = [df_clean.columns.tolist()] + df_clean.values.tolist()
  ws.update(range_name="A1", values=payload, value_input_option="USER_ENTERED")
  ws.freeze(rows=1)


def run_consolidation():
  cfg = load_config()
  gs_cfg = cfg["google_sheets"]
  bank_mappings = cfg["bank_mappings"]
  rules = cfg["categorization_rules"]

  all_new_records = []

  for file_path in STATEMENTS_DIR.glob("*.*"):
    bank_key = next(
        (b for b in bank_mappings if file_path.stem.upper().startswith(b.upper())),
        None,
    )
    if not bank_key:
      print(f"[SKIP] No bank mapping matched filename: {file_path.name}")
      continue

    parsed = parse_statement(file_path, bank_key, bank_mappings[bank_key])
    if not parsed.empty:
      parsed["Txn_Hash"] = generate_hashes(parsed)
      parsed["Source_File"] = file_path.name
      all_new_records.append(parsed)

  if not all_new_records:
    print("No valid credit rows found in statements folder.")
    return

  combined_new = pd.concat(all_new_records, ignore_index=True)
  cats = combined_new["Description"].apply(lambda d: categorize_row(d, rules))
  combined_new["Category"] = [c[0] for c in cats]
  combined_new["Sub_Category"] = [c[1] for c in cats]
  combined_new = combined_new[LEDGER_COLS]

  # Connect to Google Sheets and read existing Ledger for deduplication
  spreadsheet = connect_sheet(gs_cfg)
  ledger_ws = get_or_create_worksheet(spreadsheet, gs_cfg["ledger_tab"])
  existing_records = ledger_ws.get_all_records()

  if existing_records:
    existing_df = pd.DataFrame(existing_records)
    existing_df["Txn_Hash"] = existing_df["Txn_Hash"].astype(str)
    existing_df["Amount"] = pd.to_numeric(existing_df["Amount"], errors="coerce").fillna(0.0)
    master_df = pd.concat([existing_df, combined_new], ignore_index=True)
    master_df.drop_duplicates(subset=["Txn_Hash"], keep="first", inplace=True)
  else:
    master_df = combined_new.drop_duplicates(subset=["Txn_Hash"], keep="first").copy()

  master_df.sort_values(by=["Date", "Bank_Account"], inplace=True)

  # Build Monthly Income Statement pivot (flattened so all columns write cleanly to Sheets)
  income_only = master_df[master_df["Category"] != "Non-Income"]
  monthly_summary = pd.pivot_table(
      income_only,
      values="Amount",
      index=["Category", "Sub_Category", "Bank_Account", "Account_Number"],
      columns="Year_Month",
      aggfunc="sum",
      fill_value=0.0,
      margins=True,
      margins_name="Total",
  ).reset_index()

  # Push both tabs to Google Sheets
  summary_ws = get_or_create_worksheet(spreadsheet, gs_cfg["summary_tab"])
  write_df_to_worksheet(summary_ws, monthly_summary)
  write_df_to_worksheet(ledger_ws, master_df)

  uncat_count = (master_df["Category"] == "Uncategorized").sum()
  print(
      f"Synced to Google Sheets! Total unique rows: {len(master_df)}. "
      f"Uncategorized rows to review: {uncat_count}"
  )


if __name__ == "__main__":
  run_consolidation()