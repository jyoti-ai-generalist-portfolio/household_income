import hashlib
import io
import json
import logging
from pathlib import Path
import re
import gspread
from gspread.exceptions import WorksheetNotFound
import msoffcrypto
import numpy as np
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


def _clean_cell_text(val) -> str:
  if val is None:
    return ""
  if isinstance(val, (list, tuple, dict, set, np.ndarray, pd.Series, pd.Index)):
    return ""
  try:
    if pd.isna(val):
      return ""
  except (ValueError, TypeError):
    pass
  return re.sub(r"\s+", " ", str(val)).strip()


def _col_candidates(col_cfg) -> list[str]:
  if isinstance(col_cfg, list):
    return [_clean_cell_text(c) for c in col_cfg if _clean_cell_text(c)]
  cleaned = _clean_cell_text(col_cfg)
  return [cleaned] if cleaned else []


def _date_formats(date_format) -> list[str]:
  if isinstance(date_format, list):
    return [_clean_cell_text(fmt) for fmt in date_format if _clean_cell_text(fmt)]
  cleaned = _clean_cell_text(date_format)
  return [cleaned] if cleaned else []


def resolve_column(columns, col_cfg) -> str | None:
  col_map = {_clean_cell_text(c).lower(): c for c in columns}
  for cand in _col_candidates(col_cfg):
    matched = col_map.get(cand.lower())
    if matched is not None:
      return matched
  return None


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


def find_header_row(df_raw: pd.DataFrame, target_cols: list) -> int:
  target_set = set()
  for item in target_cols:
    target_set.update(c.lower() for c in _col_candidates(item))
  for idx, row in df_raw.head(60).iterrows():
    row_vals = {
        _clean_cell_text(v).lower()
        for v in row.values
        if _clean_cell_text(v) and _clean_cell_text(v).lower() != "nan"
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
      "statement summary",
      "brought forward",
      "please do not share your atm",
      "power of attorney",
      "pavc -",
      "imps - immediate payment service",
  )
  stop_idx = None
  for idx, row in df.iterrows():
    row_text = " ".join(
        _clean_cell_text(v).lower()
        for v in row.values
        if _clean_cell_text(v) and _clean_cell_text(v).lower() != "nan"
    )
    if any(marker in row_text for marker in footer_markers):
      stop_idx = idx
      break

    non_empty_vals = [
        _clean_cell_text(v).lower()
        for v in row.values
        if _clean_cell_text(v) and _clean_cell_text(v).lower() != "nan"
    ]
    if non_empty_vals and non_empty_vals[0] in {"total", "grand total"}:
      stop_idx = idx
      break

  if stop_idx is not None:
    return df.loc[: stop_idx - 1].copy()
  return df


def _page_has_data_rows(rows: list) -> bool:
  """True if any extracted row contains a date-like cell (i.e. real transactions)."""
  date_re = re.compile(r"^\d{1,2}[./\-](?:\d{1,2}|[A-Za-z]{3})[./\-]\d{2,4}$")
  return any(any(date_re.match(c) for c in r) for r in rows)


def _extract_page_by_geometry(page, col_bounds):
  """Fallback for PDFs whose data rows have no vertical ruling lines.

  Column x-ranges come from the header cells; each transaction row is anchored
  on its date word. Row borders (even when drawn as many short per-cell
  segments) are used when they cleanly isolate one date per band, otherwise the
  midpoints between neighbouring dates are used. Returns (rows, col_bounds).
  """
  date_re = re.compile(r"^\d{1,2}[./\-](?:\d{1,2}|[A-Za-z]{3})[./\-]\d{2,4}$")
  header_text = None
  header_bottom = None

  for t in page.find_tables():
    try:
      cells = [c for c in t.rows[0].cells if c]
      texts = [_clean_cell_text(page.crop(c).extract_text() or "") for c in cells]
    except Exception:
      continue
    joined = " ".join(texts).lower()
    if "date" in joined and ("deposit" in joined or "credit" in joined):
      col_bounds = [(c[0], c[2], tx) for c, tx in zip(cells, texts)]
      header_text = texts
      header_bottom = t.rows[0].bbox[3]
      break

  if not col_bounds:
    return [], col_bounds

  date_idx = next(
      (i for i, (_, _, tx) in enumerate(col_bounds) if "date" in tx.lower()), 0
  )
  words = page.extract_words(keep_blank_chars=False, use_text_flow=False)
  if header_bottom is not None:
    words = [w for w in words if w["top"] >= header_bottom - 1]

  dx0, dx1 = col_bounds[date_idx][0], col_bounds[date_idx][1]
  anchors = sorted(
      (w for w in words
       if date_re.match(w["text"]) and dx0 - 3 <= (w["x0"] + w["x1"]) / 2 <= dx1 + 3),
      key=lambda w: w["top"],
  )
  if not anchors:
    return ([header_text] if header_text else []), col_bounds
  a_cy = [(w["top"] + w["bottom"]) / 2 for w in anchors]

  # Horizontal separators: group edges by y, accept a y if its segments cover
  # at least half of the table width (handles per-cell segmented borders).
  tx0 = min(b[0] for b in col_bounds)
  tx1 = max(b[1] for b in col_bounds)
  by_y = {}
  for e in page.edges:
    if e["orientation"] != "h":
      continue
    by_y.setdefault(round(e["top"] * 2) / 2, []).append(
        (max(e["x0"], tx0), min(e["x1"], tx1))
    )
  seps = []
  for y, segs in by_y.items():
    segs = sorted(s_ for s_ in segs if s_[1] > s_[0])
    covered, cur0, cur1 = 0.0, None, None
    for x0, x1 in segs:
      if cur1 is None or x0 > cur1:
        if cur1 is not None:
          covered += cur1 - cur0
        cur0, cur1 = x0, x1
      else:
        cur1 = max(cur1, x1)
    if cur1 is not None:
      covered += cur1 - cur0
    if covered >= 0.5 * (tx1 - tx0):
      seps.append(y)
  seps.sort()

  def midpoint_bands():
    out = []
    for i, cy in enumerate(a_cy):
      prev_gap = (cy - a_cy[i - 1]) if i > 0 else None
      next_gap = (a_cy[i + 1] - cy) if i + 1 < len(a_cy) else None
      top = cy - prev_gap / 2 if prev_gap else cy - (next_gap or 30) / 2
      bot = cy + next_gap / 2 if next_gap else cy + (prev_gap or 30) / 2
      out.append((top, bot))
    return out

  bands = []
  ok = True
  for i, cy in enumerate(a_cy):
    above = [y for y in seps if y < cy]
    below = [y for y in seps if y > cy]
    if not above or not below:
      ok = False
      break
    bands.append((max(above), min(below)))
  if ok:
    # each band must contain exactly one date anchor
    for top, bot in bands:
      if sum(1 for cy in a_cy if top < cy < bot) != 1:
        ok = False
        break
  if not ok:
    bands = midpoint_bands()

  rows = [header_text] if header_text else []
  for top, bot in bands:
    cells = [[] for _ in col_bounds]
    for w in words:
      cy = (w["top"] + w["bottom"]) / 2
      if not (top < cy < bot):
        continue
      cx = (w["x0"] + w["x1"]) / 2
      idx = next(
          (i for i, (x0, x1, _) in enumerate(col_bounds) if x0 - 2 <= cx <= x1 + 2),
          None,
      )
      if idx is None:
        idx = min(
            range(len(col_bounds)),
            key=lambda i: min(abs(cx - col_bounds[i][0]), abs(cx - col_bounds[i][1])),
        )
      cells[idx].append(w)
    row = [
        _clean_cell_text(
            " ".join(w["text"] for w in sorted(c, key=lambda w: (round(w["top"]), w["x0"])))
        )
        for c in cells
    ]
    if any(row):
      rows.append(row)
  return rows, col_bounds


def extract_pdf_tables(pdf_path: Path) -> pd.DataFrame:
  all_rows = []
  col_bounds = None
  with pdfplumber.open(pdf_path) as pdf:
    for page in pdf.pages:
      top_text = page.extract_text() or ""
      for line in top_text.splitlines()[:15]:
        if re.search(
            r"account\s*(?:no\.?|number)|a/?c\s*(?:no\.?|number)", line, re.I
        ):
          all_rows.append([_clean_cell_text(line)])

      page_rows = []
      for table in page.extract_tables() or []:
        for row in table:
          cleaned_row = [_clean_cell_text(cell) for cell in row]
          if any(cleaned_row):
            page_rows.append(cleaned_row)

      logger.info(
          "PDF DIAG '%s' p%d: words=%d, tables=%d, table_rows=%d, has_dates=%s, h_edges=%d",
          Path(pdf_path).name, page.page_number, len(page.extract_words()),
          len(page.find_tables()), len(page_rows),
          _page_has_data_rows(page_rows),
          sum(1 for e in page.edges if e["orientation"] == "h"),
      )
      if not _page_has_data_rows(page_rows):
        geo_rows, col_bounds = _extract_page_by_geometry(page, col_bounds)
        if _page_has_data_rows(geo_rows):
          logger.info(
              "PDF '%s' page %d: ruled-table extraction found no data rows; "
              "used geometry-based extraction (%d rows)",
              Path(pdf_path).name, page.page_number, len(geo_rows),
          )
          page_rows = geo_rows
      all_rows.extend(page_rows)

  logger.info("PDF DIAG '%s': total extracted rows=%d", Path(pdf_path).name, len(all_rows))
  for r in all_rows[:6]:
    logger.info("PDF DIAG sample row: %s", r)
  if not all_rows:
    return pd.DataFrame()

  max_cols = max(len(r) for r in all_rows)
  padded_rows = [r + [""] * (max_cols - len(r)) for r in all_rows]
  return pd.DataFrame(padded_rows, dtype=str)


def _is_valid_acct(val: str) -> bool:
  v = val.strip()
  if not v or v.lower() in {"nan", "none", "null", "na", "n/a", "number", "no"}:
    return False
  return bool(re.search(r"[0-9X*]{4,}", v, re.IGNORECASE))


def extract_account_number(
    raw_df: pd.DataFrame,
    parsed_table_df: pd.DataFrame,
    bank_cfg: dict,
) -> str:
  """Extracts account number strictly from a table column or top header rows via regex."""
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
        _clean_cell_text(v)
        for v in row.values
        if _clean_cell_text(v) and _clean_cell_text(v).lower() not in {"nan", "none"}
    ]
    if not cells:
      continue

    dedup_cells = []
    for c in cells:
      if not dedup_cells or dedup_cells[-1] != c:
        dedup_cells.append(c)

    line = " ".join(dedup_cells)
    for match in re.finditer(pattern, line, flags=re.IGNORECASE):
      candidate = match.group(1).strip()
      if _is_valid_acct(candidate):
        return candidate

  return "UNKNOWN_ACCT"


def parse_dates(series: pd.Series, date_format) -> pd.Series:
  """Parses Excel date/datetime objects and string dates using explicit formats."""
  is_dt_obj = series.map(lambda x: hasattr(x, "year"))
  parsed = pd.Series(pd.NaT, index=series.index, dtype="datetime64[ns]")

  if is_dt_obj.any():
    parsed.loc[is_dt_obj] = pd.to_datetime(series.loc[is_dt_obj], errors="coerce")

  remaining_mask = parsed.isna() & series.notna()
  if remaining_mask.any():
    str_vals = series[remaining_mask].map(_clean_cell_text)
    cleaned_vals = str_vals.str.replace(r"\s+00:00:00$", "", regex=True)
    normalized_dots = cleaned_vals.str.replace(".", "/", regex=False)

    from_fmt = pd.Series(pd.NaT, index=str_vals.index, dtype="datetime64[ns]")
    candidate_fmts = _date_formats(date_format) + [
        "%d/%m/%Y",
        "%d/%m/%y",
        "%d-%m-%Y",
        "%d-%m-%y",
        "%d-%b-%Y",
        "%d-%b-%y",
        "%d %b %Y",
        "%d %b %y",
        "%Y-%m-%d",
        "%Y-%m-%d %H:%M:%S",
    ]
    seen = set()
    ordered_fmts = []
    for fmt in candidate_fmts:
      if fmt not in seen:
        seen.add(fmt)
        ordered_fmts.append(fmt)

    for fmt in ordered_fmts:
      still_nat = from_fmt.isna()
      if not still_nat.any():
        break
      parsed_try = pd.to_datetime(
          cleaned_vals[still_nat], format=fmt, errors="coerce"
      )
      missing_try = parsed_try.isna()
      if missing_try.any() and ("." in fmt or "/" in fmt):
        norm_fmt = fmt.replace(".", "/")
        parsed_try.loc[missing_try] = pd.to_datetime(
            normalized_dots[still_nat][missing_try],
            format=norm_fmt,
            errors="coerce",
        )
      from_fmt.loc[still_nat] = parsed_try

    parsed.loc[remaining_mask] = from_fmt

  return parsed

def merge_wrapped_rows(df, date_col, desc_col, joiner=""):
  """Appends remarks-only continuation rows to the transaction above."""
  df = df.copy()
  target, drop = None, []
  for idx, row in df.iterrows():
    filled = {c for c, v in row.items() if _clean_cell_text(v).lower() not in {"", "nan"}}
    if date_col in filled:
      target = idx
    elif filled == {desc_col} and target is not None:
      df.at[target, desc_col] = (_clean_cell_text(df.at[target, desc_col]) + joiner
                                 + _clean_cell_text(row[desc_col]))
      drop.append(idx)
    else:
      target = None
  return df.drop(index=drop)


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
  df.columns = [_clean_cell_text(c) for c in raw_df.iloc[header_idx]]

  # Deduplicate column names caused by horizontally merged header cells (e.g. Indian Bank)
  seen_cols = {}
  unique_cols = []
  for col in df.columns:
    if col in seen_cols:
      seen_cols[col] += 1
      unique_cols.append(f"{col}_{seen_cols[col]}")
    else:
      seen_cols[col] = 0
      unique_cols.append(col)
  df.columns = unique_cols
  _n_before_trim = len(df)
    


  if ext == ".pdf":
    logger.info(
        "PARSE DIAG '%s': raw=%s header_idx=%d header=%s rows_after_header=%d rows_after_footer_trim=%d",
        file_path.name, raw_df.shape, header_idx,
        [_clean_cell_text(c) for c in raw_df.iloc[header_idx]],
        _n_before_trim, len(df),
    )

  header_tokens = {
      _clean_cell_text(c).lower()
      for c in raw_df.iloc[header_idx]
      if _clean_cell_text(c)
  }
  if header_tokens:
    is_repeat_header = df.apply(
        lambda r: len(
            header_tokens.intersection(
                {
                    _clean_cell_text(v).lower()
                    for v in r.values
                    if _clean_cell_text(v)
                }
            )
        )
        >= 2,
        axis=1,
    )
    df = df[~is_repeat_header].copy()

  date_col = resolve_column(df.columns, bank_cfg.get("date_col"))
  desc_col = resolve_column(df.columns, bank_cfg.get("desc_col"))
  cred_col = resolve_column(df.columns, bank_cfg.get("credit_col"))

  missing_labels = []
  if not date_col and _col_candidates(bank_cfg.get("date_col")):
    missing_labels.append(bank_cfg.get("date_col"))
  if not desc_col and _col_candidates(bank_cfg.get("desc_col")):
    missing_labels.append(bank_cfg.get("desc_col"))
  if not cred_col and _col_candidates(bank_cfg.get("credit_col")):
    missing_labels.append(bank_cfg.get("credit_col"))

  if missing_labels or not all([date_col, desc_col, cred_col]):
    logger.warning(
        "Column mismatch in '%s' (%s). Missing %s; found %s",
        file_path.name,
        bank_name,
        missing_labels or ["unresolved required column"],
        df.columns.tolist(),
    )
    return pd.DataFrame()
  if bank_cfg.get("merge_wrapped_rows"):
    df = merge_wrapped_rows(df, date_col, desc_col)
  account_number = extract_account_number(raw_df, df, bank_cfg)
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
  clean["Description"] = df[desc_col].map(_clean_cell_text)

  amt_str = (
      df[cred_col]
      .fillna("0")
      .astype(str)
      .str.replace(r"[^\d.-]", "", regex=True)
  )
  clean["Amount"] = pd.to_numeric(amt_str, errors="coerce").fillna(0.0)

  raw_date_str = df[date_col].map(_clean_cell_text)
  is_divider_row = raw_date_str.str.match(r"^[*\-=_\s]+$")
  non_empty_date_mask = (
      (raw_date_str != "")
      & (raw_date_str.str.lower() != "nan")
      & (~is_divider_row)
  )
  has_txn_data_mask = (clean["Amount"] > 0) | (
      (clean["Description"] != "")
      & (clean["Description"].str.lower() != "nan")
      & (~clean["Description"].str.match(r"^[*\-=_\s]+$"))
  )
  bad_date_rows = clean[
      clean["Date"].isna() & (non_empty_date_mask | has_txn_data_mask)
  ]
  if len(bad_date_rows) > 0:
    sample_bad = df.loc[
        bad_date_rows.index, [date_col, desc_col, cred_col]
    ].head(5)
    logger.warning(
        "Skipped %d transaction row(s) with unparseable dates in '%s' (%s). Sample:\n%s",
        len(bad_date_rows),
        file_path.name,
        bank_name,
        sample_bad.to_string(),
    )

  if ext == ".pdf":
    logger.info(
        "PARSE DIAG '%s': rows=%d valid_dates=%d amount>0=%d | sample date=%r credit=%r",
        file_path.name, len(clean), int(clean["Date"].notna().sum()),
        int((clean["Amount"] > 0).sum()),
        df[date_col].head(3).tolist(), df[cred_col].head(3).tolist(),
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


def categorize_row(description: str, rules: list[dict], bank: str = "") -> tuple[str, str]:
  for rule in rules:
    banks = rule.get("banks")
    if banks and bank not in banks:
      continue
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


class _WarningCollector(logging.Handler):
  """Collects WARNING+ messages so the UI can show them per file."""

  def __init__(self):
    super().__init__(logging.WARNING)
    self.messages = []

  def emit(self, record):
    try:
      self.messages.append(record.getMessage().splitlines()[0])
    except Exception:
      pass


def detect_bank_key(file_path: Path, bank_mappings: dict):
  return next(
      (
          b
          for b in bank_mappings
          if re.search(
              rf"(?:^|[_\-\s]){re.escape(b)}(?:$|[_\-\s\.])",
              file_path.stem,
              re.IGNORECASE,
          )
      ),
      None,
  )


def parse_files(file_paths, cfg: dict):
  """Parses statement files and categorizes rows. No Google Sheets access.

  Returns (rows_df with LEDGER_COLS, per-file report as list of dicts).
  """
  bank_mappings = cfg["bank_mappings"]
  rules = cfg["categorization_rules"]
  frames, report = [], []

  for file_path in sorted(map(Path, file_paths), key=lambda p: p.name.lower()):
    entry = {"File": file_path.name, "Bank": "", "Rows": 0, "Status": "", "Notes": ""}
    collector = _WarningCollector()
    logger.addHandler(collector)
    try:
      if file_path.name.startswith("~$"):
        entry["Status"] = "Skipped (temporary file)"
        continue
      bank_key = detect_bank_key(file_path, bank_mappings)
      if not bank_key:
        entry["Status"] = "Skipped (no bank name in file name)"
        continue
      entry["Bank"] = bank_key
      parsed = parse_statement(file_path, bank_key, bank_mappings[bank_key])
      if parsed.empty:
        entry["Status"] = "No credit rows found"
        continue
      parsed["Txn_Hash"] = generate_hashes(parsed)
      parsed["Source_File"] = file_path.name
      frames.append(parsed)
      entry["Rows"] = len(parsed)
      entry["Status"] = "OK"
    except Exception as exc:
      logger.exception("FAILED processing '%s'", file_path.name)
      entry["Status"] = "Failed"
      entry["Notes"] = str(exc)
    finally:
      logger.removeHandler(collector)
      if collector.messages and not entry["Notes"]:
        entry["Notes"] = " | ".join(dict.fromkeys(collector.messages))
      report.append(entry)

  if not frames:
    return pd.DataFrame(columns=LEDGER_COLS), report

  combined = pd.concat(frames, ignore_index=True)
  cats = combined.apply(
      lambda r: categorize_row(r["Description"], rules, r["Bank_Account"]), axis=1)

  combined["Category"] = [c[0] for c in cats]
  combined["Sub_Category"] = [c[1] for c in cats]
  combined = combined.drop_duplicates(subset=["Txn_Hash"], keep="first")
  return combined[LEDGER_COLS].reset_index(drop=True), report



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

    bank_key = next(
        (
            b
            for b in bank_mappings
            if re.search(
                rf"(?:^|[_\-\s]){re.escape(b)}(?:$|[_\-\s\.])",
                file_path.stem,
                re.IGNORECASE,
            )
        ),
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
  cats = combined_new.apply(
    lambda r: categorize_row(r["Description"], rules, r["Bank_Account"]), axis=1)

  combined_new["Category"] = [c[0] for c in cats]
  combined_new["Sub_Category"] = [c[1] for c in cats]
  combined_new = combined_new[LEDGER_COLS]

  try:
    spreadsheet = connect_sheet(gs_cfg)
    ledger_ws = get_or_create_worksheet(spreadsheet, gs_cfg["ledger_tab"])
    existing_records = ledger_ws.get_all_records(numericise_ignore=["all"])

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

    master_df = master_df.sort_values(
        by=["Date", "Bank_Account", "Account_Number"]
    )

    income_only = master_df[master_df["Category"] != "Non-Income"].copy()
    income_only["Bank_Account"] = (
        income_only["Bank_Account"].fillna("").astype(str).str.strip()
    )
    income_only["Account_Number"] = (
        income_only["Account_Number"].fillna("UNKNOWN_ACCT").astype(str).str.strip()
    )

    if income_only.empty:
      monthly_summary = pd.DataFrame(
          columns=[
              "Category",
              "Sub_Category",
              "Bank_Account",
              "Account_Number",
              "Total",
          ]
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
          dropna=True,
          observed=True,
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