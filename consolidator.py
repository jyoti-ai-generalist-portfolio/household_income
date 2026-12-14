import hashlib
import io
import json
import logging
from pathlib import Path
import re
import gspread
from gspread.exceptions import WorksheetNotFound
import msoffcrypto
import openpyxl
import pandas as pd
import pdfplumber

BASE_DIR = Path(__file__).parent
STATEMENTS_DIR = BASE_DIR / "statements"
LOGS_DIR = BASE_DIR / "logs"
LOG_FILE = LOGS_DIR / "consolidator.log"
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

logger = logging.getLogger("income_consolidator")


def setup_logging() -> None:
  """Logs to both logs/consolidator.log and the console."""
  LOGS_DIR.mkdir(parents=True, exist_ok=True)
  logger.setLevel(logging.INFO)
  logger.handlers.clear()

  formatter = logging.Formatter(
      "%(asctime)s | %(levelname)-8s | %(message)s",
      datefmt="%Y-%m-%d %H:%M:%S",
  )

  file_handler = logging.FileHandler(LOG_FILE, mode="a", encoding="utf-8")
  file_handler.setLevel(logging.INFO)
  file_handler.setFormatter(formatter)

  console_handler = logging.StreamHandler()
  console_handler.setLevel(logging.INFO)
  console_handler.setFormatter(formatter)

  logger.addHandler(file_handler)
  logger.addHandler(console_handler)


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
    logger.info("Creating missing worksheet tab: '%s'", title)
    return spreadsheet.add_worksheet(title=title, rows=rows, cols=cols)


def load_excel_unmerged(file_or_stream, password: str = "") -> pd.DataFrame:
  """Opens an .xlsx file/stream, unmerges all cell ranges, and fills merged values."""
  enc_file = None
  try:
    if password:
      decrypted_stream = io.BytesIO()
      if hasattr(file_or_stream, "seek"):
        file_or_stream.seek(0)
        office_file = msoffcrypto.OfficeFile(file_or_stream)
      else:
        enc_file = open(file_or_stream, "rb")
        office_file = msoffcrypto.OfficeFile(enc_file)
      office_file.load_key(password=password)
      office_file.decrypt(decrypted_stream)
      decrypted_stream.seek(0)
      wb = openpyxl.load_workbook(decrypted_stream, data_only=True)
    else:
      wb = openpyxl.load_workbook(file_or_stream, data_only=True)

    ws = wb.active

    for merged_range in list(ws.merged_cells.ranges):
      min_col, min_row, max_col, max_row = merged_range.bounds
      anchor_val = ws.cell(row=min_row, column=min_col).value
      ws.unmerge_cells(str(merged_range))
      for r in range(min_row, max_row + 1):
        for c in range(min_col, max_col + 1):
          ws.cell(row=r, column=c, value=anchor_val)

    rows = []
    for row in ws.iter_rows(values_only=True):
      clean_row = [
          ""
          if v is None
          else (
              str(int(v)) if isinstance(v, float) and v.is_integer() else str(v)
          )
          for v in row
      ]
      rows.append(clean_row)
    wb.close()
    return pd.DataFrame(rows, dtype=str)
  finally:
    if enc_file is not None:
      enc_file.close()



def find_header_row(df_raw: pd.DataFrame, target_cols: list[str]) -> int:
  target_set = {c.strip().lower() for c in target_cols if c}
  for idx, row in df_raw.head(60).iterrows():
    row_vals = {
        str(v).strip().lower()
        for v in row.values
        if pd.notna(v) and str(v).strip().lower() != "nan"
    }
    if len(target_set.intersection(row_vals)) >= 2:
      return int(idx)
  return -1


def trim_footer_rows(df: pd.DataFrame) -> pd.DataFrame:
  """Trims trailing summary, disclaimer, and legend rows after the statement table."""
  footer_markers = (
      "end of the statement",
      "commonly used abbreviations",
      "disclaimer",
  )
  stop_idx = None
  for idx, row in df.iterrows():
    row_text = " ".join(
        str(v).strip().lower()
        for v in row.values
        if pd.notna(v) and str(v).strip() and str(v).strip().lower() != "nan"
    )
    if any(marker in row_text for marker in footer_markers):
      stop_idx = idx
      break

    non_empty_vals = [
        str(v).strip().lower()
        for v in row.values
        if pd.notna(v) and str(v).strip() and str(v).strip().lower() != "nan"
    ]
    if non_empty_vals and non_empty_vals[0] in {"total", "grand total"}:
      stop_idx = idx
      break

  if stop_idx is not None:
    return df.loc[: stop_idx - 1].copy()
  return df


def extract_pdf_tables(pdf_path: Path) -> pd.DataFrame:
  all_rows = []
  with pdfplumber.open(pdf_path) as pdf:
    for page in pdf.pages:
      for table in page.extract_tables():
        all_rows.extend(table)
  return pd.DataFrame(all_rows)


def _is_valid_acct(val: str) -> bool:
  v = val.strip()
  if not v or v.lower() in {"nan", "none", "null", "na", "n/a", "number", "no"}:
    return False
  # Require at least 4 digits or masked X/* characters so words like "None" or "VIRTUAL" never match
  return bool(re.search(r"[0-9X*]{4,}", v, re.IGNORECASE))


def extract_account_number(
    raw_df: pd.DataFrame,
    parsed_table_df: pd.DataFrame,
    bank_cfg: dict,
    file_path: Path | None = None,
) -> str:
  """Extracts account number from table column, header rows, or filename."""
  acct_col = (bank_cfg.get("account_col") or "").strip()
  if acct_col and acct_col in parsed_table_df.columns:
    vals = parsed_table_df[acct_col].dropna().astype(str).str.strip()
    for v in vals:
      if _is_valid_acct(v):
        return v

  default_regex = (
      r"(?:Account\s*(?:No\.?|Number|#)|A/?C\s*(?:No\.?|Number)?|Acct\s*No\.?)"
      r"\s*[:\-–]?\s*([X*0-9A-Za-z\-]{4,25})"
  )
  pattern = bank_cfg.get("account_regex") or default_regex

  for _, row in raw_df.head(45).iterrows():
    cells = [
        str(v).strip()
        for v in row.values
        if pd.notna(v)
        and str(v).strip()
        and str(v).strip().lower() not in {"nan", "none"}
    ]
    if not cells:
      continue

    # Deduplicate adjacent identical cells from unmerging (e.g., SBI)
    dedup_cells = []
    for c in cells:
      if not dedup_cells or dedup_cells[-1] != c:
        dedup_cells.append(c)

    line = " ".join(dedup_cells)
    for match in re.finditer(pattern, line, flags=re.IGNORECASE):
      candidate = match.group(1).strip()
      if _is_valid_acct(candidate):
        return candidate

  # Fallback: extract account number from filename (e.g., XXXXXXXX5371, 370200100000814, 52952040242)
  if file_path is not None:
    fn_match = re.search(
        r"(?:^|[_\-\s])([X*]{4,}\d{3,6}|\d{9,18})(?:$|[_\-\s\.])",
        file_path.stem,
    )
    if fn_match and _is_valid_acct(fn_match.group(1)):
      return fn_match.group(1)

  return "UNKNOWN_ACCT"



def parse_dates(series: pd.Series, date_format: str | None) -> pd.Series:
  """Parses Excel date/datetime objects and string dates reliably."""
  parsed = pd.to_datetime(series, errors="coerce")

  remaining_mask = parsed.isna() & series.notna()
  if remaining_mask.any():
    str_vals = series[remaining_mask].astype(str).str.strip()
    if date_format:
      from_fmt = pd.to_datetime(str_vals, format=date_format, errors="coerce")
    else:
      from_fmt = pd.Series(pd.NaT, index=str_vals.index)

    still_nat = from_fmt.isna()
    if still_nat.any():
      from_fmt.loc[still_nat] = pd.to_datetime(
          str_vals[still_nat], dayfirst=True, errors="coerce"
      )

    parsed.loc[remaining_mask] = from_fmt

  return parsed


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
    if password:
      decrypted_stream = io.BytesIO()
      with open(file_path, "rb") as enc_file:
        office_file = msoffcrypto.OfficeFile(enc_file)
        office_file.load_key(password=password)
        office_file.decrypt(decrypted_stream)
      decrypted_stream.seek(0)
      raw_df = pd.read_excel(
          decrypted_stream, header=None, dtype=str, engine="calamine"
      )
    else:
      raw_df = pd.read_excel(
          file_path, header=None, dtype=str, engine="calamine"
      )
  elif ext == ".pdf":
    raw_df = extract_pdf_tables(file_path)
  else:
    raise ValueError(f"Unsupported file extension '{ext}'")

  if raw_df.empty:
    logger.warning("Empty table/content in '%s' (%s)", file_path.name, bank_name)
    return pd.DataFrame()

  header_idx = find_header_row(raw_df, expected_cols)
  if header_idx < 0:
    logger.warning(
        "Could not locate header row in '%s' (%s). Expected columns like %s",
        file_path.name,
        bank_name,
        expected_cols,
    )
    return pd.DataFrame()

  df = raw_df.iloc[header_idx + 1 :].copy()
  df.columns = [str(c).strip() for c in raw_df.iloc[header_idx]]
  df = trim_footer_rows(df)

  date_col = bank_cfg["date_col"]
  desc_col = bank_cfg["desc_col"]
  cred_col = bank_cfg["credit_col"]

  missing_cols = [c for c in [date_col, desc_col, cred_col] if c not in df.columns]
  if missing_cols:
    logger.warning(
        "Column mismatch in '%s' (%s). Missing %s; found %s",
        file_path.name,
        bank_name,
        missing_cols,
        df.columns.tolist(),
    )
    return pd.DataFrame()

  
  account_number = extract_account_number(raw_df, df, bank_cfg, file_path=file_path)
  
  if account_number == "UNKNOWN_ACCT":
    logger.warning(
        "Could not detect account number in '%s' (%s); using 'UNKNOWN_ACCT'",
        file_path.name,
        bank_name,
    )

  

  clean = pd.DataFrame(index=df.index)
  clean["Bank_Account"] = str(bank_name).strip()
  clean["Account_Number"] = str(account_number or "UNKNOWN_ACCT").strip()
  clean["Date"] = parse_dates(df[date_col], bank_cfg.get("date_format"))


  clean["Description"] = (
      df[desc_col]
      .fillna("")
      .astype(str)
      .str.replace(r"\s+", " ", regex=True)
      .str.strip()
  )

  amt_str = (
      df[cred_col]
      .fillna("0")
      .astype(str)
      .str.replace(r"[^\d.-]", "", regex=True)
  )
  clean["Amount"] = pd.to_numeric(amt_str, errors="coerce").fillna(0.0)

  raw_date_str = df[date_col].fillna("").astype(str).str.strip()
  non_empty_date_mask = (raw_date_str != "") & (raw_date_str.str.lower() != "nan")
  has_txn_data_mask = (clean["Amount"] > 0) | (
      (clean["Description"] != "") & (clean["Description"].str.lower() != "nan")
  )
  bad_date_rows = clean[
      clean["Date"].isna() & (non_empty_date_mask | has_txn_data_mask)
  ]
  if len(bad_date_rows) > 0:
    logger.warning(
        "Skipped %d transaction row(s) with unparseable dates in '%s' (%s)",
        len(bad_date_rows),
        file_path.name,
        bank_name,
    )

  clean = clean[(clean["Date"].notna()) & (clean["Amount"] > 0)].copy()
  clean["Year_Month"] = clean["Date"].dt.to_period("M").astype(str)
  clean["Date"] = clean["Date"].dt.strftime("%Y-%m-%d")

  return clean[[
      "Year_Month",
      "Date",
      "Bank_Account",
      "Account_Number",
      "Description",
      "Amount",
  ]]


def categorize_row(description: str, rules: list[dict]) -> tuple[str, str]:
  for rule in rules:
    if re.search(rule["pattern"], description):
      exclude_pat = rule.get("exclude_pattern")
      if exclude_pat and re.search(exclude_pat, description):
        continue
      return rule["category"], rule["sub_category"]
  return "Uncategorized", "Needs Review"


def generate_hashes(df: pd.DataFrame) -> pd.Series:
  base_key = (
      df["Bank_Account"].fillna("").astype(str).str.strip()
      + "|"
      + df["Account_Number"].fillna("UNKNOWN_ACCT").astype(str).str.strip()
      + "|"
      + df["Date"].fillna("").astype(str).str.strip()
      + "|"
      + df["Description"].fillna("").astype(str).str.lower().str.strip()
      + "|"
      + pd.to_numeric(df["Amount"], errors="coerce")
      .fillna(0.0)
      .map(lambda x: f"{x:.2f}")
  )
  seq = base_key.groupby(base_key).cumcount().astype(str)
  full_key = (base_key + "|" + seq).astype(str)
  return full_key.map(
      lambda s: hashlib.sha256(str(s).encode("utf-8")).hexdigest()[:16]
  )


def write_df_to_worksheet(ws: gspread.Worksheet, df: pd.DataFrame):
  """Clears worksheet and writes headers + rows in a single batch API call."""
  ws.clear()
  df_clean = df.fillna("")
  payload = [df_clean.columns.tolist()] + df_clean.values.tolist()
  ws.update(range_name="A1", values=payload, value_input_option="RAW")
  ws.freeze(rows=1)




def run_consolidation():
  setup_logging()
  logger.info("========== Starting Household Income Consolidation ==========")

  if not STATEMENTS_DIR.exists():
    logger.error("Statements directory does not exist: %s", STATEMENTS_DIR)
    return

  cfg = load_config()
  gs_cfg = cfg["google_sheets"]
  bank_mappings = cfg["bank_mappings"]
  rules = cfg["categorization_rules"]

  all_new_records = []
  succeeded_files = 0
  failed_files = 0
  skipped_files = 0

  statement_files = sorted(
      [p for p in STATEMENTS_DIR.iterdir() if p.is_file()],
      key=lambda p: p.name.lower(),
  )
  logger.info("Found %d file(s) in '%s'", len(statement_files), STATEMENTS_DIR)

  for file_path in statement_files:
    if file_path.name.startswith("~$"):
      logger.info("Skipping temporary lock file '%s'", file_path.name)
      skipped_files += 1
      continue

    # Replace lines 351-354 in run_consolidation():
    bank_key = next(
        (b for b in bank_mappings if re.search(rf"(?:^|[_\-\s]){re.escape(b)}(?:$|[_\-\s\.])", file_path.stem, re.IGNORECASE)),
        None,
    )

    
    if not bank_key:
      logger.warning(
          "Skipping '%s' — no bank prefix matched in rules_config.json",
          file_path.name,
      )
      skipped_files += 1
      continue

    try:
      parsed = parse_statement(file_path, bank_key, bank_mappings[bank_key])
      if parsed.empty:
        logger.warning(
            "No valid credit rows extracted from '%s' (%s)",
            file_path.name,
            bank_key,
        )
        succeeded_files += 1
        continue

      parsed["Txn_Hash"] = generate_hashes(parsed)
      parsed["Source_File"] = file_path.name
      all_new_records.append(parsed)
      succeeded_files += 1
      logger.info(
          "Parsed %d credit row(s) from '%s' (%s | Acct: %s)",
          len(parsed),
          file_path.name,
          bank_key,
          parsed["Account_Number"].iloc[0],
      )
    except Exception:
      failed_files += 1
      logger.exception(
          "FAILED processing '%s' (%s) — continuing with remaining files",
          file_path.name,
          bank_key,
      )

  logger.info(
      "File summary: %d succeeded, %d failed, %d skipped",
      succeeded_files,
      failed_files,
      skipped_files,
  )

  if not all_new_records:
    logger.warning("No valid credit rows found to sync to Google Sheets.")
    return

  combined_new = pd.concat(all_new_records, ignore_index=True)
  cats = combined_new["Description"].apply(lambda d: categorize_row(d, rules))
  combined_new["Category"] = [c[0] for c in cats]
  combined_new["Sub_Category"] = [c[1] for c in cats]
  combined_new = combined_new[LEDGER_COLS]

  try:
    spreadsheet = connect_sheet(gs_cfg)
    ledger_ws = get_or_create_worksheet(spreadsheet, gs_cfg["ledger_tab"])
    existing_records = ledger_ws.get_all_records()

    if existing_records:
      existing_df = pd.DataFrame(existing_records)
      for col in LEDGER_COLS:
        if col not in existing_df.columns:
          existing_df[col] = ""
      existing_df["Txn_Hash"] = existing_df["Txn_Hash"].astype(str)
      existing_df["Amount"] = pd.to_numeric(
          existing_df["Amount"], errors="coerce"
      ).fillna(0.0)
      before_dedup = len(existing_df) + len(combined_new)
      master_df = pd.concat([existing_df, combined_new], ignore_index=True)
      master_df.drop_duplicates(subset=["Txn_Hash"], keep="first", inplace=True)
      dedup_removed = before_dedup - len(master_df)
    else:
      master_df = combined_new.drop_duplicates(
          subset=["Txn_Hash"], keep="first"
      ).copy()
      dedup_removed = len(combined_new) - len(master_df)

    master_df.sort_values(
        by=["Date", "Bank_Account", "Account_Number"], inplace=True
    )

    income_only = master_df[master_df["Category"] != "Non-Income"].copy()
    income_only["Bank_Account"] = income_only["Bank_Account"].fillna("").astype(str)
    income_only["Account_Number"] = (
        income_only["Account_Number"].fillna("UNKNOWN_ACCT").astype(str)
    )

    if income_only.empty:
      monthly_summary = pd.DataFrame(
          columns=["Category", "Sub_Category", "Bank_Account", "Account_Number", "Total"]
      )
    else:
      monthly_summary = pd.pivot_table(
          income_only,
          values="Amount",
          index=["Category", "Sub_Category", "Bank_Account", "Account_Number"],
          columns="Year_Month",
          aggfunc="sum",
          fill_value=0.0,
          margins=True,
          margins_name="Total",
          dropna=False,
      )
      if isinstance(monthly_summary.columns, pd.MultiIndex):
        monthly_summary.columns = [
            " | ".join(str(x) for x in col if str(x) != "").strip()
            for col in monthly_summary.columns
        ]
      monthly_summary = monthly_summary.reset_index()

    summary_ws = get_or_create_worksheet(spreadsheet, gs_cfg["summary_tab"])
    write_df_to_worksheet(summary_ws, monthly_summary)
    write_df_to_worksheet(ledger_ws, master_df)

  except Exception:
    logger.exception("FAILED syncing data to Google Sheets")
    return

  uncat_count = int((master_df["Category"] == "Uncategorized").sum())
  uncat_df = master_df[master_df["Category"] == "Uncategorized"]
  if not uncat_df.empty:
    top_desc = uncat_df["Description"].value_counts().head(10)
    logger.info("Top uncategorized descriptions:\n%s", top_desc.to_string())

  logger.info(
      "Synced to Google Sheets! Total unique rows: %d | Duplicates skipped: %d | Uncategorized to review: %d",
      len(master_df),
      dedup_removed,
      uncat_count,
  )


if __name__ == "__main__":
  run_consolidation()