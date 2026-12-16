"""Fixed deposits: FD tab in the Google Sheet, interest calendar, reconciliation."""
import re
from datetime import date

import pandas as pd
import streamlit as st

import consolidator as cs

COLS = ["FD_Number", "Bank", "Account_Number", "Principal", "Rate", "Start_Date",
        "Maturity_Date", "Payout_Mode", "Payout_Basis", "Status", "Renewed_From", "Notes",
        "Owner_1", "Owner_2", "Owner_3"]
OWNER_COLS = ["Owner_1", "Owner_2", "Owner_3"]
MODES = ["Monthly", "Quarterly", "Annual", "Cumulative"]
BASES = ["From start date", "Calendar quarter"]
STATUSES = ["Active", "Renewed", "Closed"]
_sheet = _ledger = _inr = None


def init(get_spreadsheet, load_ledger, inr):
  global _sheet, _ledger, _inr
  _sheet, _ledger, _inr = get_spreadsheet, load_ledger, inr


# ---------------- data ----------------
def _ws():
  tab = cs.load_config()["google_sheets"].get("fd_tab", "FD")
  return cs.get_or_create_worksheet(_sheet(), tab)


def _date(v):
  if isinstance(v, str):
    v = v.strip()
    return pd.to_datetime(v, errors="coerce", dayfirst=not re.match(r"\d{4}-", v))
  return pd.to_datetime(v, errors="coerce")


def _text(v):
  if v is None or (not isinstance(v, str) and pd.isna(v)):
    return ""
  if isinstance(v, float) and v.is_integer():
    v = int(v)
  return str(v).strip()


def _num(v):
  return pd.to_numeric(re.sub(r"[^\d.]", "", _text(v)), errors="coerce")


def _bank(v):
  cfg = cs.load_config()
  name = _text(v).lower()
  for b in cfg["bank_mappings"]:
    if name == b.lower():
      return b
  for alias, b in cfg.get("fd", {}).get("bank_aliases", {}).items():
    if alias in name:
      return b
  for b in cfg["bank_mappings"]:
    if re.search(rf"\b{b.lower()}\b", name):
      return b
  return _text(v).upper()


def owner_names():
  return cs.load_config().get("fd", {}).get("owners", [])


def _owners(cells):
  """Matches full or first names; a cell may hold several ("Jyoti & Jahnavi")."""
  found, unknown = [], []
  for part in re.split(r"[,&/;+\n]|\band\b", " , ".join(cells), flags=re.I):
    part = " ".join(part.split())
    if not part:
      continue
    name = next((n for n in owner_names()
                 if part.lower() in (n.lower(), n.split()[0].lower())), None)
    if name is None:
      unknown.append(part)
    elif name not in found:
      found.append(name)
  return found, unknown


def _with_owners(df):
  return df.assign(Owners=[", ".join(str(v) for v in r if str(v))
                           for r in df[OWNER_COLS].fillna("").values])


def clean(df):
  """Validates rows. Returns (clean_df, error_messages)."""
  rows, errors, seen = [], [], set()
  banks = cs.load_config()["bank_mappings"]
  for n, r in enumerate(df.to_dict("records"), 1):
    t = {c: _text(r.get(c)) for c in COLS}
    if not any(t[c] for c in ("FD_Number", "Principal", "Account_Number")):
      continue
    p, rate = _num(r.get("Principal")), _num(r.get("Rate"))
    if pd.notna(rate) and 0 < rate < 1:
      rate *= 100  # Excel percentage cells
    s, m = _date(r.get("Start_Date")), _date(r.get("Maturity_Date"))
    mode = next((x for x in MODES if x[0].lower() == t["Payout_Mode"][:1].lower()), "")
    if t["Payout_Mode"].lower().startswith(("y", "reinv")):
      mode = "Annual" if t["Payout_Mode"][0].lower() == "y" else "Cumulative"
    bank = _bank(t["Bank"])
    bad = [name for name, ok in [
        ("FD number", t["FD_Number"]), ("bank", bank in banks),
        ("account number", len(re.sub(r"\D", "", t["Account_Number"])) >= 4),
        ("principal", pd.notna(p) and p > 0), ("rate", pd.notna(rate) and 0 < rate < 25),
        ("dates", pd.notna(s) and pd.notna(m) and m > s), ("payout mode", mode)] if not ok]
    names, unknown = _owners([t[c] for c in OWNER_COLS])
    if unknown or len(names) > 3:
      bad.append(f"owners ({', '.join(unknown) or 'more than 3'})")
    t.update(zip(OWNER_COLS, (names + ["", "", ""])[:3]))
    if (bank, t["FD_Number"]) in seen:
      bad.append("duplicate FD number")
    seen.add((bank, t["FD_Number"]))
    if bad:
      errors.append(f"Row {n} ({t['FD_Number'] or 'no FD#'}): check {', '.join(bad)}")
      continue
    t.update(Bank=bank, Principal=float(p), Rate=float(rate), Payout_Mode=mode,
             Start_Date=s.strftime("%Y-%m-%d"), Maturity_Date=m.strftime("%Y-%m-%d"),
             Payout_Basis=t["Payout_Basis"] or BASES[0], Status=t["Status"] or "Active")
    rows.append(t)
  return pd.DataFrame(rows, columns=COLS), errors


@st.cache_data(ttl=900)
def load_fds() -> pd.DataFrame:
  values = _ws().get_all_values(value_render_option="UNFORMATTED_VALUE")
  if not values or not any(values[0]):
    return pd.DataFrame(columns=COLS)
  header = [str(h) for h in values[0]]
  if "FD_Number" not in header:
    raise RuntimeError("The FD tab has other data in it. Rename that tab, then retry.")
  df = pd.DataFrame([r + [""] * (len(header) - len(r)) for r in values[1:]], columns=header)
  df = df.reindex(columns=COLS, fill_value="")
  for c in ("Principal", "Rate"):
    df[c] = pd.to_numeric(df[c], errors="coerce")
  return df[df["FD_Number"].astype(str) != ""].reset_index(drop=True)


def save(df):
  """Writes first, then clears leftover rows, so a failed write loses nothing."""
  ws = _ws()
  values = [COLS] + df[COLS].fillna("").values.tolist()
  if len(values) > ws.row_count:
    ws.resize(rows=len(values) + 100)
  ws.update(range_name="A1", values=values, value_input_option="RAW")
  if ws.row_count > len(values):
    ws.batch_clear([f"A{len(values) + 1}:O{ws.row_count}"])
  load_fds.clear()


# ---------------- calculations ----------------
def schedule(f):
  """[(due_date, gross_interest)] for one FD."""
  s, m = pd.Timestamp(f["Start_Date"]), pd.Timestamp(f["Maturity_Date"])
  p, r = float(f["Principal"]), float(f["Rate"]) / 100
  if f["Payout_Mode"] == "Cumulative":  # quarterly compounding, paid at maturity
    return [(m, p * ((1 + r / 4) ** (4 * (m - s).days / 365) - 1))]
  step = {"Monthly": 1, "Quarterly": 3, "Annual": 12}[f["Payout_Mode"]]
  if f["Payout_Basis"] == "Calendar quarter":  # month / quarter / FY ends
    ends = [d for d in pd.date_range(s, m, freq="ME")
            if s < d < m and (d.month - 3) % step == 0]
  else:
    ends, i = [], 1
    while (d := s + pd.DateOffset(months=step * i)) < m:
      ends.append(d)
      i += 1
  out, prev = [], s
  for d in ends + [m]:
    out.append((d, p * r * (d - prev).days / 365))
    prev = d
  return out


def payouts(fds, first, last):
  rows = []
  for f in _with_owners(fds).to_dict("records"):
    for due, amt in schedule(f):
      if first <= due <= last:
        rows.append({"Month": due.strftime("%Y-%m"), "Due": due, "Bank": f["Bank"],
                     "Account": re.sub(r"\D", "", str(f["Account_Number"]))[-4:],
                     "FD_Number": f["FD_Number"], "Mode": f["Payout_Mode"],
                     "Principal": f["Principal"], "Expected": round(amt, 2),
                     "Owners": f["Owners"], "Notes": f["Notes"]})
  return pd.DataFrame(rows, columns=["Month", "Due", "Bank", "Account", "FD_Number",
                                     "Mode", "Principal", "Expected", "Owners", "Notes"])


def reconcile(fds, ledger, first, last, tol):
  exp = payouts(fds, first, last)
  led = ledger.assign(Month=ledger["Date"].str[:7], Bank=ledger["Bank_Account"],
                      Account=ledger["Account_Number"].str.replace(r"\D", "", regex=True).str[-4:])
  led = led[led["Month"].between(first.strftime("%Y-%m"), last.strftime("%Y-%m"))]
  got = led[led["Sub_Category"] == "FD Interest"][["Month", "Bank", "Account", "Amount"]]
  # Cumulative FDs arrive as one maturity credit: interest = credit - principal
  extra, used = [], set()
  mat = led[led["Sub_Category"] == "FD Principal / Maturity"]
  for x in exp[exp["Mode"] == "Cumulative"].itertuples():
    hit = mat[(mat["Month"] == x.Month) & (mat["Bank"] == x.Bank) & (mat["Account"] == x.Account)
              & mat["Amount"].between(x.Principal + .85 * x.Expected, x.Principal + 1.1 * x.Expected)
              & ~mat.index.isin(used)]
    if len(hit):
      used.add(hit.index[0])
      extra.append({"Month": x.Month, "Bank": x.Bank, "Account": x.Account,
                    "Amount": hit["Amount"].iloc[0] - x.Principal})
  if extra:
    got = pd.concat([got, pd.DataFrame(extra)])
  keys = ["Month", "Bank", "Account"]
  e = exp.groupby(keys, as_index=False).agg(
      Expected=("Expected", "sum"), Due=("Due", "max"),
      FDs=("FD_Number", lambda s: ", ".join(s)))
  g = got.groupby(keys, as_index=False).agg(Received=("Amount", "sum"))
  out = e.merge(g, on=keys, how="outer")
  out[["Expected", "Received"]] = out[["Expected", "Received"]].astype(float).fillna(0)
  out["Difference"] = out["Received"] - out["Expected"]

  def status(r):
    if r["Expected"] == 0:
      return "Unexpected credit"
    if abs(r["Difference"]) <= r["Expected"] * tol / 100:
      return "OK"
    if r["Difference"] > 0:
      return "Excess"
    if r["Due"] >= pd.Timestamp(date.today()):
      return "Not due yet"
    return "Missing" if r["Received"] == 0 else "Short"

  out["Status"] = out.apply(status, axis=1) if len(out) else ""
  return out.sort_values(keys)


# ---------------- UI ----------------
def maturing_panel():
  """Dashboard: FDs maturing this month (and overdue ones), with renewal."""
  fds = load_fds()
  end = pd.Timestamp(date.today()) + pd.offsets.MonthEnd(0)
  due = fds[(fds["Status"] == "Active") & (pd.to_datetime(fds["Maturity_Date"]) <= end)]
  st.subheader("FDs maturing this month")
  if due.empty:
    st.caption("None.")
    return
  summary = due.groupby("Bank", as_index=False).agg(FDs=("FD_Number", "count"),
                                                     Principal=("Principal", "sum"))
  st.dataframe(summary.assign(Principal=summary["Principal"].map(_inr)), hide_index=True)
  st.dataframe(_with_owners(due)[["Bank", "FD_Number", "Owners", "Maturity_Date", "Principal",
                                  "Rate", "Payout_Mode", "Notes"]],
               hide_index=True)
  with st.expander("Renew or close an FD"):
    i = st.selectbox("FD", due.index,
                     format_func=lambda i: f"{due.at[i, 'Bank']} {due.at[i, 'FD_Number']}")
    old = due.loc[i]
    start = pd.Timestamp(old["Maturity_Date"])
    principal = float(old["Principal"])
    if old["Payout_Mode"] == "Cumulative":
      principal = round(principal + schedule(old)[0][1], 2)
    k = f"r{i}_"
    number = st.text_input("New FD number", key=k + "n")
    p = st.number_input("Principal", value=principal, key=k + "p")
    rate = st.number_input("Rate %", value=float(old["Rate"]), step=0.05, key=k + "r")
    s = st.date_input("Start date", value=start, key=k + "s")
    m = st.date_input("Maturity date", value=start + pd.DateOffset(years=1), key=k + "m")
    mode = st.selectbox("Payout mode", MODES, MODES.index(old["Payout_Mode"]), key=k + "o")
    owners = st.multiselect("Owners (first is primary)", owner_names(),
                            [old[c] for c in OWNER_COLS if old[c] in owner_names()],
                            max_selections=3, key=k + "w")
    notes = st.text_input("Notes", value=str(old["Notes"]), key=k + "t")
    c1, c2 = st.columns(2)
    if c1.button("Save renewal", type="primary"):
      new = {**old.to_dict(), "FD_Number": number, "Principal": p, "Rate": rate,
             "Start_Date": str(s), "Maturity_Date": str(m), "Payout_Mode": mode,
             "Status": "Active", "Renewed_From": old["FD_Number"], "Notes": notes,
             **dict(zip(OWNER_COLS, (owners + ["", "", ""])[:3]))}
      fresh = fds.copy()
      fresh.at[i, "Status"] = "Renewed"
      # A bank may keep the same FD number on renewal
      if number.strip() == str(old["FD_Number"]):
        fresh.at[i, "FD_Number"] = f"{number} (till {old['Maturity_Date']})"
      good, errors = clean(pd.concat([fresh, pd.DataFrame([new])], ignore_index=True))
      if errors:
        st.error("; ".join(errors))
      else:
        save(good)
        st.rerun()
    if c2.button("Close without renewal"):
      fds.at[i, "Status"] = "Closed"
      save(fds)
      st.rerun()


def page_fd():
  st.header("Fixed deposits")
  fds = load_fds()
  cal, rec, edit, up = st.tabs(["Interest calendar", "Reconcile", "Edit FDs", "Upload Excel"])
  today = date.today()
  fy = date(today.year - (today.month < 4), 4, 1)
  tol = cs.load_config().get("fd", {}).get("tolerance_pct", 10.5)

  with cal:
    first = pd.Timestamp(st.date_input("12 months starting", fy)).replace(day=1)
    x = payouts(fds, first, first + pd.DateOffset(months=12, days=-1))
    if x.empty:
      st.info("No interest expected in this period.")
    else:
      pv = x.pivot_table(index=["Bank", "Account"], columns="Month", values="Expected",
                         aggfunc="sum", fill_value=0, margins=True, margins_name="Total")
      st.caption("Gross expected interest (before TDS), by credit account (last 4 digits).")
      st.dataframe(pv.map(_inr))
      month = st.selectbox("FD-wise detail for", sorted(x["Month"].unique()))
      st.dataframe(x[x["Month"] == month].drop(columns=["Month", "Principal"]), hide_index=True)

  with rec:
    c1, c2 = st.columns(2)
    a = pd.Timestamp(c1.date_input("From month", fy)).replace(day=1)
    b = pd.Timestamp(c2.date_input("To month", today)) + pd.offsets.MonthEnd(0)
    if st.button("Run reconciliation", type="primary"):
      _ledger.clear()
      st.session_state["recon"] = reconcile(fds, _ledger(), a, b, tol)
    res = st.session_state.get("recon")
    if res is not None:
      show_all = st.toggle("Show matched rows too")
      view = res if show_all else res[~res["Status"].isin(["OK", "Not due yet"])]
      if view.empty:
        st.success("No discrepancies.")
      else:
        money = {c: view[c].map(_inr) for c in ("Expected", "Received", "Difference")}
        st.dataframe(view.assign(**money).drop(columns="Due"), hide_index=True)
        st.download_button("Download CSV", view.to_csv(index=False), "fd_reconciliation.csv")

  with edit:
    st.caption("Add rows at the bottom, edit any cell, or delete rows, then save.")
    src = fds.assign(**{c: pd.to_datetime(fds[c], errors="coerce").dt.date
                        for c in ("Start_Date", "Maturity_Date")})
    cc = st.column_config
    edited = st.data_editor(src, num_rows="dynamic", hide_index=True, key="fd_edit",
                            column_config={
        **{c: cc.SelectboxColumn(options=owner_names()) for c in OWNER_COLS},
        "Bank": cc.SelectboxColumn(options=list(cs.load_config()["bank_mappings"])),
        "Start_Date": cc.DateColumn(format="DD/MM/YYYY"),
        "Maturity_Date": cc.DateColumn(format="DD/MM/YYYY"),
        "Payout_Mode": cc.SelectboxColumn(options=MODES),
        "Payout_Basis": cc.SelectboxColumn(options=BASES),
        "Status": cc.SelectboxColumn(options=STATUSES)})
    if st.button("Save FD register"):
      good, errors = clean(edited)
      if errors:
        st.error("Nothing saved. " + "; ".join(errors))
      else:
        save(good)
        st.session_state.pop("recon", None)
        st.rerun()

  with up:
    upload_tab(fds)


def upload_tab(fds):
  f = st.file_uploader("Your current FD list", type=["xlsx", "xls", "csv"])
  if not f:
    return
  header = st.number_input("Header row number", 1, 50, 1) - 1
  if f.name.lower().endswith(".csv"):
    raw = pd.read_csv(f, header=header)
  else:
    book = pd.ExcelFile(f, engine="calamine")
    raw = book.parse(st.selectbox("Sheet", book.sheet_names), header=header)
  raw.columns = [str(c).strip() for c in raw.columns]
  hints = {"FD_Number": "fd|deposit no", "Bank": "bank", "Account_Number": "a/?c|account",
           "Principal": "principal|amount", "Rate": "rate|roi|%", "Start_Date": "start|open|from",
           "Maturity_Date": "matur|due", "Payout_Mode": "mode|payout|frequency|interest pay",
           "Notes": "note|remark",
           "Owner_1": "holder|owner", "Owner_2": "(holder|owner).*2|second|joint",
           "Owner_3": "(holder|owner).*3|third"}
  options = ["(none)"] + list(raw.columns)
  mapping = {}
  for col, pattern in hints.items():
    guess = next((c for c in raw.columns if re.search(pattern, c, re.I)), "(none)")
    pick = st.selectbox(col.replace("_", " "), options, options.index(guess), key="map_" + col)
    if pick != "(none)":
      mapping[col] = raw[pick]
  good, errors = clean(pd.DataFrame(mapping))
  for e in errors[:20]:
    st.error(e)
  st.dataframe(good, hide_index=True)
  st.caption(f"{len(good)} valid, {len(errors)} with problems. Matching FD numbers are updated.")
  if st.button(f"Import {len(good)} FD(s)", type="primary", disabled=good.empty):
    merged = {(r["Bank"], str(r["FD_Number"])): r for r in fds.to_dict("records")}
    cols = set(mapping)
    if cols & set(OWNER_COLS):
      cols |= set(OWNER_COLS)
    for r in good.to_dict("records"):
      key = (r["Bank"], r["FD_Number"])
      merged[key] = {**merged.get(key, r), **{c: r[c] for c in cols}}
    save(pd.DataFrame(list(merged.values()), columns=COLS))
    st.success("Imported.")
