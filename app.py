"""Household Income Consolidator - local UI (Streamlit).

Run on demand with run_app.sh / run_app.bat. It only listens on 127.0.0.1 and
stops when you click "Quit app" (or close the terminal).
"""

import json
import os
import re
import tempfile
import time
from datetime import date
from pathlib import Path

import pandas as pd
import streamlit as st
from gspread.exceptions import WorksheetNotFound  # noqa: F401  (used by consolidator)
from gspread.utils import rowcol_to_a1

import consolidator as cs
import fd

LEDGER_COLS = cs.LEDGER_COLS
MONTHS = ["Jan", "Feb", "Mar", "Apr", "May", "Jun",
          "Jul", "Aug", "Sep", "Oct", "Nov", "Dec"]
CUSTOM_CATS_FILE = cs.BASE_DIR / "custom_categories.json"
ALLOWED_SUFFIXES = {".xls", ".xlsx", ".csv", ".pdf"}
EDIT_COLS = ["Category", "Sub_Category"]


# --------------------------------------------------------------------------
# Setup / Google Sheets access
# --------------------------------------------------------------------------
@st.cache_resource
def _init_logging():
  cs.setup_logging()
  return True


@st.cache_resource(show_spinner="Connecting to Google Sheets...")
def get_spreadsheet():
  cfg = cs.load_config()
  return cs.connect_sheet(cfg["google_sheets"])


def _ledger_ws():
  gs_cfg = cs.load_config()["google_sheets"]
  return cs.get_or_create_worksheet(get_spreadsheet(), gs_cfg["ledger_tab"])


def _summary_ws():
  gs_cfg = cs.load_config()["google_sheets"]
  return cs.get_or_create_worksheet(get_spreadsheet(), gs_cfg["summary_tab"])


def _read_values(ws):
  """Reads all cells without Sheets turning text like 007401... into numbers."""
  return ws.get_all_values(value_render_option="UNFORMATTED_VALUE")


@st.cache_data(ttl=900, show_spinner="Loading ledger from Google Sheets...")
def load_ledger() -> pd.DataFrame:
  values = _read_values(_ledger_ws())
  if len(values) <= 1:
    return pd.DataFrame(columns=LEDGER_COLS)
  header = [str(h) for h in values[0]]
  rows = [r + [""] * (len(header) - len(r)) for r in values[1:]]
  df = pd.DataFrame(rows, columns=header)
  for col in LEDGER_COLS:
    if col not in df.columns:
      df[col] = ""
  df["Amount"] = pd.to_numeric(df["Amount"], errors="coerce").fillna(0.0)
  for col in LEDGER_COLS:
    if col != "Amount":
      df[col] = df[col].astype(str).str.strip()
  df = df[df["Txn_Hash"] != ""].reset_index(drop=True)
  return df[LEDGER_COLS]


def _rows_for_sheet(df: pd.DataFrame) -> list:
  out = []
  for rec in df[LEDGER_COLS].itertuples(index=False):
    row = []
    for col, v in zip(LEDGER_COLS, rec):
      if v is None or (isinstance(v, float) and pd.isna(v)):
        v = ""
      row.append(float(v) if col == "Amount" else str(v))
    out.append(row)
  return out


def append_ledger_rows(new_df: pd.DataFrame) -> None:
  ws = _ledger_ws()
  first = ws.row_values(1)
  if not any(first):
    ws.update(range_name="A1", values=[LEDGER_COLS], value_input_option="RAW")
    ws.freeze(rows=1)
  elif "Txn_Hash" not in first:
    raise RuntimeError("The Ledger tab has data but no header row. "
                       "Clear the tab, then import again.")
  ws.append_rows(_rows_for_sheet(new_df), value_input_option="RAW")


def update_categories(changes: dict) -> int:
  """changes: {Txn_Hash: (category, sub_category)}. Updates only those cells."""
  ws = _ledger_ws()
  values = _read_values(ws)  # fresh read so row numbers are never stale
  header = [str(h) for h in values[0]]
  h_i, c_i, s_i = (header.index(c) for c in ("Txn_Hash", *EDIT_COLS))
  row_of = {}
  for r, row in enumerate(values[1:], start=2):
    if len(row) > h_i and str(row[h_i]) != "":
      row_of[str(row[h_i])] = r
  updates = []
  for h, (cat, sub) in changes.items():
    r = row_of.get(str(h))
    if r is None:
      continue
    updates.append({"range": rowcol_to_a1(r, c_i + 1), "values": [[cat]]})
    updates.append({"range": rowcol_to_a1(r, s_i + 1), "values": [[sub]]})
  for i in range(0, len(updates), 400):
    ws.batch_update(updates[i:i + 400], value_input_option="RAW")
  return len(updates) // 2

def update_ledger_row(txn_hash: str, values: dict) -> bool:
  """Updates the given columns of the one row with this Txn_Hash (read fresh, so row
  numbers are never stale). Txn_Hash itself is never changed."""
  ws = _ledger_ws()
  data = _read_values(ws)
  header = [str(h) for h in data[0]]
  h_i = header.index("Txn_Hash")
  r = next((i for i, row in enumerate(data[1:], start=2)
            if len(row) > h_i and str(row[h_i]) == txn_hash), None)
  if r is None:
    return False
  updates = [{"range": rowcol_to_a1(r, header.index(c) + 1), "values": [[v]]}
             for c, v in values.items() if c in header and c != "Txn_Hash"]
  ws.batch_update(updates, value_input_option="RAW")
  return True


def sheet_summary_df(ledger: pd.DataFrame, year: str) -> pd.DataFrame:
  """Same layout the old multi-year tab used, limited to one year."""
  d = ledger[(ledger["Category"] != "Non-Income") & ledger["Date"].str.startswith(str(year))]
  if d.empty:
    return pd.DataFrame(columns=["Category", "Sub_Category", "Bank_Account", "Account_Number", "Total"])
  pv = pd.pivot_table(
      d, values="Amount",
      index=["Category", "Sub_Category", "Bank_Account", "Account_Number"],
      columns="Year_Month", aggfunc="sum", fill_value=0.0,
      margins=True, margins_name="Total", observed=True,
  )
  return pv.reset_index()


def write_summary_tab(ledger: pd.DataFrame, year: str) -> None:
  cs.write_df_to_worksheet(_summary_ws(), sheet_summary_df(ledger, year))


def after_ledger_change() -> None:
  """Reload ledger, then refresh the Google Sheet summary tab (current year)."""
  load_ledger.clear()
  try:
    ledger = load_ledger()
    years = {d[:4] for d in ledger["Date"] if d[:4].isdigit()}
    year = str(date.today().year)
    if year not in years and years:
      year = max(years)
    write_summary_tab(ledger, year)
  except Exception as exc:
    cs.logger.exception("Summary tab refresh failed")
    st.session_state["flash_error"] = f"Saved, but the summary tab failed: {exc}"


# --------------------------------------------------------------------------
# Categories
# --------------------------------------------------------------------------
def _load_custom() -> list:
  try:
    return [tuple(x) for x in json.loads(CUSTOM_CATS_FILE.read_text("utf-8"))]
  except Exception:
    return []


def _save_custom(pairs: list) -> None:
  CUSTOM_CATS_FILE.write_text(json.dumps(sorted(set(pairs)), indent=2), "utf-8")


SEP = " > "


def pair_label(cat, sub) -> str:
  return f"{cat}{SEP}{sub}"


def split_label(label: str):
  cat, _, sub = str(label).partition(SEP)
  return cat.strip(), sub.strip()


def known_pairs(extra: pd.DataFrame | None = None) -> list:
  """All valid (Category, Sub_Category) pairs: rules + ledger + custom + current rows."""
  pairs = {("Uncategorized", "Needs Review")}
  for r in cs.load_config()["categorization_rules"]:
    pairs.add((r["category"], r["sub_category"]))
  try:
    led = load_ledger()
    pairs |= set(zip(led["Category"], led["Sub_Category"]))
  except Exception:
    pass
  if extra is not None and not extra.empty:
    pairs |= set(zip(extra["Category"], extra["Sub_Category"]))
  pairs |= set(_load_custom())
  return sorted(p for p in pairs if p[0] and p[1])


def classification_config(extra=None) -> dict:
  """One linked dropdown instead of two independent ones."""
  labels = [pair_label(c, s_) for c, s_ in known_pairs(extra)]
  return {
      "Classification": st.column_config.SelectboxColumn(
          "Category > Sub_Category", options=labels, required=True, width="large"),
      "Category": None,
      "Sub_Category": None,
  }


def with_classification(df: pd.DataFrame) -> pd.DataFrame:
  out = df.copy()
  out["Classification"] = [pair_label(c, s_) for c, s_ in zip(out["Category"], out["Sub_Category"])]
  return out


def apply_classification(df: pd.DataFrame) -> pd.DataFrame:
  """Writes the chosen Classification back into Category / Sub_Category."""
  out = df.copy()
  parts = [split_label(x) for x in out["Classification"]]
  out["Category"] = [p[0] for p in parts]
  out["Sub_Category"] = [p[1] for p in parts]
  return out.drop(columns="Classification")


def diff_changes(orig: pd.DataFrame, edited: pd.DataFrame) -> dict:
  changes = {}
  for i in range(len(orig)):
    o, e = orig.iloc[i], edited.iloc[i]
    if (o["Category"], o["Sub_Category"]) != (e["Category"], e["Sub_Category"]):
      changes[str(o["Txn_Hash"])] = (str(e["Category"]), str(e["Sub_Category"]))
  return changes


def txn_editor(df: pd.DataFrame, key: str) -> pd.DataFrame:
  cols = ["Date", "Bank_Account", "Account_Number", "Description", "Amount",
          "Classification", "Txn_Hash", "Category", "Sub_Category"]
  src = with_classification(df.reset_index(drop=True))
  cfg = classification_config(df)
  cfg["Txn_Hash"] = None  # hidden but kept in the returned frame
  cfg["Amount"] = st.column_config.NumberColumn("Amount", format="%.2f")
  edited = st.data_editor(
      src[cols], key=key, hide_index=True,
      disabled=[c for c in cols if c != "Classification"],
      column_config=cfg, num_rows="fixed",
  )
  return apply_classification(edited)


# --------------------------------------------------------------------------
# Formatting + summary table
# --------------------------------------------------------------------------
def inr(x) -> str:
  try:
    x = float(x)
  except (TypeError, ValueError):
    return ""
  if abs(x) < 0.005:
    return "-"
  whole, dec = f"{abs(x):.2f}".split(".")
  if len(whole) > 3:
    head, tail = whole[:-3], whole[-3:]
    head = re.sub(r"(\d)(?=(\d\d)+$)", r"\1,", head)
    whole = f"{head},{tail}"
  return f"{'-' if x < 0 else ''}{whole}.{dec}"


def year_slice(ledger: pd.DataFrame, year: str, include_non_income: bool) -> pd.DataFrame:
  d = ledger[ledger["Date"].str.startswith(str(year))].copy()
  if not include_non_income:
    d = d[d["Category"] != "Non-Income"]
  return d


def monthly_table(ledger, year, by_account, include_non_income):
  """Returns (display_df, targets, bold_positions). targets[i] drives the popup."""
  d = year_slice(ledger, year, include_non_income)
  if d.empty:
    return pd.DataFrame(), [], []
  d["Month"] = d["Date"].str[5:7].astype(int)
  keys = ["Category", "Sub_Category"] + (["Bank_Account", "Account_Number"] if by_account else [])
  pv = d.pivot_table(index=keys, columns="Month", values="Amount",
                     aggfunc="sum", fill_value=0.0)
  pv = pv.reindex(columns=range(1, 13), fill_value=0.0)
  pv.columns = MONTHS
  pv["Total"] = pv.sum(axis=1)
  extra_cols = ["Bank_Account", "Account_Number"] if by_account else []

  rows, targets, bold = [], [], []
  for cat, g in pv.groupby(level=0, sort=True):
    sub_tot = g.sum(numeric_only=True)
    rows.append({"Category": cat, "Sub_Category": "(all)",
                 **{c: "" for c in extra_cols}, **sub_tot.to_dict()})
    targets.append((cat, None, None, None))
    bold.append(len(rows) - 1)
    for idx, r in g.iterrows():
      idx = idx if isinstance(idx, tuple) else (idx,)
      sub = idx[1]
      bank, acct = (idx[2], idx[3]) if by_account else (None, None)
      rows.append({"Category": "", "Sub_Category": sub,
                   **({"Bank_Account": bank, "Account_Number": acct} if by_account else {}),
                   **r.to_dict()})
      targets.append((cat, sub, bank, acct))
  grand = pv.sum(numeric_only=True)
  rows.append({"Category": "TOTAL", "Sub_Category": "", **{c: "" for c in extra_cols},
               **grand.to_dict()})
  targets.append((None, None, None, None))
  bold.append(len(rows) - 1)
  disp = pd.DataFrame(rows)
  return disp, targets, bold


def detail_rows(ledger, year, include_non_income, target) -> pd.DataFrame:
  cat, sub, bank, acct = target
  d = year_slice(ledger, year, include_non_income)
  if cat:
    d = d[d["Category"] == cat]
  if sub:
    d = d[d["Sub_Category"] == sub]
  if bank:
    d = d[d["Bank_Account"] == bank]
  if acct:
    d = d[d["Account_Number"] == acct]
  return d.sort_values(["Date", "Bank_Account"]).reset_index(drop=True)


@st.dialog("Transactions", width="large")
def details_dialog(target, year, include_non_income):
  cat, sub, bank, acct = target
  label = " > ".join(x for x in (cat, sub, bank, acct) if x) or "All categories"
  st.markdown(f"**{label}**  |  {year}")
  ledger = load_ledger()
  d = detail_rows(ledger, year, include_non_income, target)
  if d.empty:
    st.info("No transactions.")
    return
  st.caption(f"{len(d)} transaction(s), total Rs. {inr(d['Amount'].sum())}. "
             "Pick a Category > Sub_Category below and save.")
  edited = txn_editor(d, key=f"dlg_{label}_{year}")
  if st.button("Save changes", type="primary", key="dlg_save"):
    changes = diff_changes(d, edited)
    if not changes:
      st.info("Nothing changed.")
    else:
      n = update_categories(changes)
      after_ledger_change()
      st.session_state["flash"] = f"Updated {n} transaction(s)."
      st.rerun()

@st.dialog("Edit ledger entry", width="large")
def ledger_entry_dialog(txn_hash):
  load_ledger.clear()
  led = load_ledger()
  hit = led[led["Txn_Hash"] == txn_hash]
  if hit.empty:
    st.error("This entry no longer exists. Use 'Refresh from Google Sheets' and try again.")
    return
  row = hit.iloc[0]
  k = f"le_{txn_hash}_"
  banks = sorted(set(led["Bank_Account"]) | set(cs.load_config()["bank_mappings"])
                 | {row["Bank_Account"]})
  labels = [pair_label(c, s_) for c, s_ in known_pairs()]
  cur = pair_label(row["Category"], row["Sub_Category"])
  if cur not in labels:
    labels.append(cur)
  when = pd.to_datetime(row["Date"], errors="coerce")

  a, b = st.columns(2)
  with a:
    new_date = st.date_input("Date", when.date() if pd.notna(when) else date.today(),
                             min_value=date(2000, 1, 1), max_value=date(2100, 12, 31),
                             format="DD/MM/YYYY", key=k + "d")
    bank = st.selectbox("Bank_Account", banks, banks.index(row["Bank_Account"]), key=k + "b")
    acct = st.text_input("Account_Number", row["Account_Number"], key=k + "a")
    amount = st.number_input("Amount", min_value=0.0, value=float(row["Amount"]),
                             step=0.01, format="%.2f", key=k + "m")
  with b:
    cls = st.selectbox("Category > Sub_Category", labels, labels.index(cur), key=k + "c")
    src = st.text_input("Source_File", row["Source_File"], key=k + "s")
    st.text_input("Txn_Hash (fixed, identifies the row)", row["Txn_Hash"],
                  disabled=True, key=k + "h")
  desc = st.text_area("Description", row["Description"], key=k + "t")

  if st.button("Save changes", type="primary", key=k + "save"):
    cat, sub = split_label(cls)
    new = {"Year_Month": new_date.strftime("%Y-%m"), "Date": new_date.strftime("%Y-%m-%d"),
           "Bank_Account": bank, "Account_Number": acct.strip(), "Category": cat,
           "Sub_Category": sub, "Description": desc.strip(), "Amount": float(amount),
           "Source_File": src.strip()}
    changed = {c: v for c, v in new.items()
               if (round(v, 2) != round(float(row[c]), 2) if c == "Amount"
                   else str(v) != str(row[c]))}
    if not changed:
      st.info("Nothing changed.")
    elif not new["Description"] or new["Amount"] <= 0:
      st.error("Description cannot be empty and Amount must be above zero.")
    elif update_ledger_row(txn_hash, changed):
      after_ledger_change()
      st.session_state["flash"] = f"Updated the entry ({', '.join(changed)})."
      st.rerun()
    else:
      st.error("Could not find this row in the sheet. Refresh and try again.")

# --------------------------------------------------------------------------
# Pages
# --------------------------------------------------------------------------
def page_import():
  st.header("Import statements")
  cfg = cs.load_config()

  mode = st.radio("Where are the statements?",
                  ["Upload files", "Read a folder on this computer"], horizontal=True)
  uploads, folder = [], ""
  if mode == "Upload files":
    uploads = st.file_uploader(
        "Select one or more statement files (.xls, .xlsx, .csv, .pdf). "
        "The bank name must be in the file name, e.g. ICICI_..., HDFC_..., SBI_...",
        accept_multiple_files=True, type=[s.strip(".") for s in ALLOWED_SUFFIXES])
  else:
    folder = st.text_input("Folder path", value=str(cs.STATEMENTS_DIR))

  if st.button("Parse statements", type="primary"):
    with st.spinner("Reading statements..."):
      with tempfile.TemporaryDirectory() as tmp:
        paths = []
        if mode == "Upload files":
          for i, up in enumerate(uploads or []):
            p = Path(tmp) / up.name
            if p.exists():
              p = Path(tmp) / f"{i}_{up.name}"
            p.write_bytes(up.getbuffer())
            paths.append(p)
        else:
          fp = Path(folder).expanduser()
          if not fp.is_dir():
            st.error(f"Folder not found: {fp}")
          else:
            paths = [p for p in fp.iterdir()
                     if p.is_file() and p.suffix.lower() in ALLOWED_SUFFIXES]
        if not paths:
          st.warning("No statement files to parse.")
        else:
          parsed, report = cs.parse_files(paths, cfg)
          load_ledger.clear()
          try:
            existing = set(load_ledger()["Txn_Hash"])
          except Exception as exc:
            st.error(f"Could not read the ledger from Google Sheets: {exc}")
            return
          is_new = ~parsed["Txn_Hash"].isin(existing)
          new_rows = parsed[is_new].copy()
          new_rows.insert(0, "Import", True)
          new_rows["_uncat"] = (new_rows["Category"] == "Uncategorized").astype(int)
          new_rows = new_rows.sort_values(["_uncat", "Date"], ascending=[False, True]) \
                             .drop(columns="_uncat").reset_index(drop=True)
          st.session_state["staged"] = {
              "new": new_rows, "report": pd.DataFrame(report),
              "parsed": len(parsed), "dups": int((~is_new).sum()),
              "run_id": time.time(),
          }

  staged = st.session_state.get("staged")
  if not staged:
    return

  st.subheader("Files")
  st.dataframe(staged["report"], hide_index=True)

  new_rows = staged["new"]
  uncat = int((new_rows["Category"] == "Uncategorized").sum()) if len(new_rows) else 0
  c1, c2, c3 = st.columns(3)
  c1.metric("Credit rows found", staged["parsed"])
  c2.metric("New rows to import", len(new_rows))
  c3.metric("Already in ledger (skipped)", staged["dups"])

  if new_rows.empty:
    st.success("Nothing new to import - everything is already in the ledger.")
    return

  st.subheader("Review rows before saving")
  if uncat:
    st.warning(f"{uncat} row(s) are Uncategorized (shown first). Pick a "
               "Category > Sub_Category below, or untick Import to leave a row out.")
  view = with_classification(new_rows)
  cfgc = classification_config(new_rows)
  cfgc["Txn_Hash"] = None
  cfgc["Year_Month"] = None
  cfgc["Amount"] = st.column_config.NumberColumn("Amount", format="%.2f")
  cfgc["Import"] = st.column_config.CheckboxColumn("Import", default=True)
  edited = st.data_editor(
      view, key=f"staged_{staged['run_id']}", hide_index=True, num_rows="fixed",
      disabled=[c for c in view.columns if c not in ("Classification", "Import")],
      column_config=cfgc)
  edited = apply_classification(edited)
  chosen = edited[edited["Import"]].drop(columns="Import")
  st.caption(f"{len(chosen)} row(s) selected, total Rs. {inr(chosen['Amount'].sum())}")

  if st.button(f"Save {len(chosen)} row(s) to Google Sheets", type="primary",
               disabled=chosen.empty):
    with st.spinner("Saving..."):
      append_ledger_rows(chosen)
      after_ledger_change()
    st.session_state.pop("staged", None)
    st.session_state["flash"] = f"Saved {len(chosen)} new row(s) to the ledger."
    st.rerun()


def page_ledger():
  st.header("Ledger - edit saved rows")
  ledger = load_ledger()
  if ledger.empty:
    st.info("The ledger is empty. Import some statements first.")
    return
  ledger = ledger.assign(Year=ledger["Date"].str[:4])

  c1, c2, c3, c4 = st.columns(4)
  years = sorted(ledger["Year"].unique(), reverse=True)
  year = c1.selectbox("Year", ["All"] + years)
  cats = c2.multiselect("Category", sorted(ledger["Category"].unique()))
  subs = c3.multiselect("Sub_Category", sorted(ledger["Sub_Category"].unique()))
  banks = c4.multiselect("Bank", sorted(ledger["Bank_Account"].unique()))

  dts = pd.to_datetime(ledger["Date"], errors="coerce").dropna()
  lo, hi = (dts.min().date(), dts.max().date()) if len(dts) else (date.today(), date.today())
  e1, e2, e3 = st.columns([1, 1, 2])
  limits = dict(min_value=date(2000, 1, 1), max_value=date(2100, 12, 31),
                format="DD/MM/YYYY")
  d_from = e1.date_input("From date", lo, **limits)
  d_to = e2.date_input("To date", hi, **limits)
  text = e3.text_input("Search description")
  if d_from > d_to:
    st.warning("'From date' is after 'To date'.")
    return

  d = ledger[(ledger["Date"] >= str(d_from)) & (ledger["Date"] <= str(d_to))]
  if year != "All":
    d = d[d["Year"] == year]
  if cats:
    d = d[d["Category"].isin(cats)]
  if subs:
    d = d[d["Sub_Category"].isin(subs)]
  if banks:
    d = d[d["Bank_Account"].isin(banks)]
  if text:
    d = d[d["Description"].str.contains(text, case=False, regex=False)]
  d = d.sort_values(["Date", "Bank_Account"], ascending=[False, True]).reset_index(drop=True)

  quick = st.toggle("Quick-edit categories in the table (instead of opening a popup)")
  st.caption(f"{len(d)} row(s), total Rs. {inr(d['Amount'].sum())}.")

  if quick:
    st.caption("Save your edits before changing the filters.")
    sig = f"{year}|{cats}|{subs}|{banks}|{text}|{d_from}|{d_to}|{len(ledger)}"
    edited = txn_editor(d, key=f"ledger_{hash(sig)}")
    changes = diff_changes(d, edited)
    if st.button(f"Save {len(changes)} change(s)", type="primary", disabled=not changes):
      n = update_categories(changes)
      after_ledger_change()
      st.session_state["flash"] = f"Updated {n} transaction(s)."
      st.rerun()
    return

  st.caption("Click a row (checkbox on the left) to open it and edit every field.")
  n = st.session_state.setdefault("ledger_tbl_n", 0)
  cols = ["Date", "Bank_Account", "Account_Number", "Description", "Amount",
          "Category", "Sub_Category"]
  event = st.dataframe(
      d[cols], hide_index=True, on_select="rerun", selection_mode="single-row",
      key=f"ledger_tbl_{n}",
      column_config={"Amount": st.column_config.NumberColumn("Amount", format="%.2f")})
  rows = event.selection.rows if event and event.selection else []
  if rows:
    st.session_state["ledger_open"] = str(d.iloc[rows[0]]["Txn_Hash"])
    st.session_state["ledger_tbl_n"] = n + 1  # new key clears the selection
    st.rerun()
  pending = st.session_state.pop("ledger_open", None)
  if pending:
    ledger_entry_dialog(pending)


def page_summary():
  st.header("Monthly income statement")
  ledger = load_ledger()
  if ledger.empty:
    st.info("The ledger is empty. Import some statements first.")
    return

  years = sorted({d[:4] for d in ledger["Date"] if d[:4].isdigit()}, reverse=True)
  cur = str(date.today().year)
  default = years.index(cur) if cur in years else 0
  c1, c2, c3 = st.columns([1, 1, 1])
  year = c1.selectbox("Year", years, index=default)
  by_account = c2.toggle("Split by bank account", value=False)
  incl = c3.toggle("Include Non-Income (internal transfers)", value=False)

  disp, targets, bold = monthly_table(ledger, year, by_account, incl)
  if disp.empty:
    st.info(f"No income rows in {year}.")
    return

  num_cols = MONTHS + ["Total"]
  styler = (disp.style
            .format({c: inr for c in num_cols})
            .apply(lambda r: ["font-weight: bold" if r.name in bold else ""] * len(r), axis=1))
  st.caption("Click a row (checkbox on the left) to see and edit its transactions.")
  n = st.session_state.setdefault("tbl_n", 0)
  event = st.dataframe(styler, hide_index=True, on_select="rerun",
                       selection_mode="single-row", key=f"summary_tbl_{n}")
  rows = event.selection.rows if event and event.selection else []
  if rows:
    st.session_state["detail_target"] = (targets[rows[0]], year, incl)
    st.session_state["tbl_n"] = n + 1  # new key clears the selection
    st.rerun()

  pending = st.session_state.pop("detail_target", None)
  if pending:
    details_dialog(*pending)

  if st.button(f"Write {year} summary to the Google Sheet tab"):
    write_summary_tab(ledger, year)
    st.success("Summary tab updated.")


# --------------------------------------------------------------------------
def sidebar():
  st.sidebar.title("Income Consolidator")
  page = st.sidebar.radio(
      "Go to", ["Import statements", "Monthly income statement", "Ledger (edit rows)", "Fixed deposits"])
  if st.sidebar.button("Refresh from Google Sheets"):
    st.cache_data.clear()
    st.rerun()

  with st.sidebar.expander("Add a Category > Sub_Category"):
    cats = sorted({c for c, _ in known_pairs()})
    c_pick = st.selectbox("Existing category", ["(new category)"] + cats, key="new_cat_pick")
    c_new = st.text_input("New category name", key="new_cat") if c_pick == "(new category)" else ""
    s_new = st.text_input("Sub_Category", key="new_sub")
    cat_final = (c_new if c_pick == "(new category)" else c_pick).strip()
    if st.button("Add", key="add_cat") and cat_final and s_new.strip():
      _save_custom(_load_custom() + [(cat_final, s_new.strip())])
      st.success("Added. It now appears in the dropdowns.")

  st.sidebar.divider()
  if st.sidebar.button("Quit app"):
    st.sidebar.success("Stopped. You can close this tab.")
    time.sleep(0.5)
    os._exit(0)
  return page


def main():
  st.set_page_config(page_title="Income Consolidator", layout="wide")
  _init_logging()
  fd.init(get_spreadsheet, load_ledger, inr)
  page = sidebar()
  msg = st.session_state.pop("flash", None)
  if msg:
    st.toast(msg)
    err = st.session_state.pop("flash_error", None)
    if err:
      st.error(err)
  try:
    {"Import statements": page_import,
     "Monthly income statement": page_summary,
     "Ledger (edit rows)": page_ledger,
     "Fixed deposits": fd.page_fd}[page]()
  except Exception as exc:
    st.error(f"Something went wrong: {exc}")
    st.caption("Check that service_account.json is next to app.py and that the Google Sheet "
               "is shared with the service account's email address.")
    cs.logger.exception("UI error")


if __name__ == "__main__":
  main()