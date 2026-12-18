"""Fixed deposits: FD tab in the Google Sheet, interest calendar, reconciliation."""
import json
import re
from datetime import date

import pandas as pd
import streamlit as st
from st_aggrid import AgGrid

import consolidator as cs

COLS = ["FD_Number", "Bank", "Account_Number", "Principal", "Rate", "Start_Date",
        "Maturity_Date", "Payout_Mode", "Payout_Basis", "Status", "Renewed_From", "Notes",
        "Owner_1", "Owner_2", "Owner_3", "Issuer", "Closed_Date", "Past_Terms"]
TERM_COLS = ["Bank", "Account_Number", "Principal", "Rate", "Start_Date", "Maturity_Date",
             "Payout_Mode", "Payout_Basis"]
OWNER_COLS = ["Owner_1", "Owner_2", "Owner_3"]
MODES = ["Monthly", "Quarterly", "Annual", "Cumulative"]
BASES = ["From start date", "Calendar quarter"]
CLOSED = "Closed/Matured"
STATUSES = ["Active", CLOSED]
NON_BANK_HINTS = ("home finance", "post office", "postal", "finance ltd")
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


def _status(v):
  """Closed only if it says Closed or Matured; blank or anything else is Active."""
  words = set(re.findall(r"[a-z]+", _text(v).lower()))
  return CLOSED if words and words <= {"closed", "matured"} else "Active"


def _key(number):
  """Unique key: FD / receipt number, ignoring spaces, case and leading zeros."""
  return re.sub(r"\s", "", _text(number)).upper().lstrip("0")


def _default_basis(bank, issuer=""):
  """Default only: bank FDs of banks in quarter_end_banks start as calendar quarter."""
  banks = cs.load_config().get("fd", {}).get("quarter_end_banks", ["SACO", "SBI"])
  return BASES[1] if not _text(issuer) and bank in banks else BASES[0]


def _parse_basis(v):
  t = _text(v).lower()
  if re.search(r"quarter|calendar|q/e", t):
    return BASES[1]
  if "start" in t:
    return BASES[0]
  return ""


def _basis(f):
  """The FD's own stored basis; falls back to the default only when blank/invalid."""
  return _parse_basis(f.get("Payout_Basis")) or _default_basis(f.get("Bank"), f.get("Issuer"))


def _terms(f):
  """Earlier terms of a renewed FD (same number), oldest first."""
  return json.loads(_text(f.get("Past_Terms")) or "[]")


def roll(old, new):
  """A new term starting on/after the old maturity is a renewal: keep the old term."""
  terms = _terms(old)
  if _text(old.get("Maturity_Date")) and _text(new["Start_Date"]) >= _text(old["Maturity_Date"]):
    reinvested = old["Payout_Mode"] == "Cumulative" and new["Principal"] > old["Principal"]
    terms.append({**{c: old[c] for c in TERM_COLS}, "Reinvested": bool(reinvested)})
  return {**new, "Past_Terms": json.dumps(terms, default=float) if terms else ""}


def _fold_archived(df):
  """Turns old '123 (till date)' rows into past terms of FD 123."""
  rows = df.to_dict("records")
  current = {_key(r["FD_Number"]): r for r in rows if " (till " not in r["FD_Number"]}
  keep = []
  for r in sorted(rows, key=lambda r: str(r["Start_Date"])):
    base = current.get(_key(r["FD_Number"].split(" (till ")[0]))
    if " (till " in r["FD_Number"] and base:
      base["Past_Terms"] = json.dumps(
          _terms(base) + [{c: r[c] for c in TERM_COLS}], default=float)
    else:
      keep.append(r)
  order = {r["FD_Number"]: i for i, r in enumerate(rows)}
  return pd.DataFrame(sorted(keep, key=lambda r: order[r["FD_Number"]]), columns=COLS)


def issuers():
  return cs.load_config().get("fd", {}).get("issuers", [])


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
    if not t["Issuer"] and any(h in t["Bank"].lower() for h in NON_BANK_HINTS):
      t["Issuer"] = t["Bank"]  # non-bank FD: linked bank still needed
      t["Bank"] = "POSTOFFICE" if re.search(r"post\s*office|postal", t["Issuer"], re.I) else ""
     # non-bank FD: linked bank still needed
    bank = _bank(t["Bank"])
    status, closed = _status(t["Status"]), _date(r.get("Closed_Date"))
    closed = closed.strftime("%Y-%m-%d") if status == CLOSED and pd.notna(closed) else ""
    bad = [name for name, ok in [
        ("FD number", t["FD_Number"]), ("linked bank (where interest is credited)", bank in banks),
        ("account number", len(re.sub(r"\D", "", t["Account_Number"])) >= 4),
        ("principal", pd.notna(p) and p > 0), ("rate", pd.notna(rate) and 0 < rate < 25),
        ("dates", pd.notna(s) and pd.notna(m) and m > s), ("payout mode", mode)] if not ok]
    names, unknown = _owners([t[c] for c in OWNER_COLS])
    if unknown or len(names) > 3:
      bad.append(f"owners ({', '.join(unknown) or 'more than 3'})")
    t.update(zip(OWNER_COLS, (names + ["", "", ""])[:3]))
    if closed and pd.notna(s) and pd.Timestamp(closed) <= s:
      bad.append("closed date")
    if _key(t["FD_Number"]) in seen:
      bad.append("duplicate FD number")
    seen.add(_key(t["FD_Number"]))
    if bad:
      errors.append(f"Row {n} ({t['FD_Number'] or 'no FD#'}): check {', '.join(bad)}")
      continue
    t.update(Bank=bank, Principal=float(p), Rate=float(rate), Payout_Mode=mode,
             Start_Date=s.strftime("%Y-%m-%d"), Maturity_Date=m.strftime("%Y-%m-%d"),
             Payout_Basis=_basis({**t, "Bank": bank}), Status=status, Closed_Date=closed)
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
  for c in ("FD_Number", "Account_Number", "Issuer", "Closed_Date", "Notes", "Past_Terms"):
    df[c] = df[c].map(_text)
  df["Status"] = df["Status"].map(_status)
  df["Rate"] = df["Rate"].round(4)
  if len(df):
    df["Payout_Basis"] = [_basis(r) for r in df.to_dict("records")]
  df["Bank"] = df["Bank"].map(lambda b: _bank(b) if _text(b) else "")
  return _fold_archived(df[df["FD_Number"] != ""]).reset_index(drop=True)


def save(df):
  """Writes first, then clears leftover rows, so a failed write loses nothing."""
  ws = _ws()
  if ws.col_count < len(COLS):
    ws.resize(cols=len(COLS))
  values = [COLS] + df[COLS].fillna("").values.tolist()
  if len(values) > ws.row_count:
    ws.resize(rows=len(values) + 100)
  ws.update(range_name="A1", values=values, value_input_option="RAW")
  if ws.row_count > len(values):
    ws.batch_clear([f"A{len(values) + 1}:{chr(64 + len(COLS))}{ws.row_count}"])
  load_fds.clear()


# ---------------- calculations ----------------
def _flat(f):
  """Banks whose full periods pay a flat principal x rate x months/12 (set in config)."""
  banks = cs.load_config().get("fd", {}).get("flat_interest_banks", ["SACO"])
  return not _text(f.get("Issuer")) and f.get("Bank") in banks


def _on_boundary(s, step, calendar):
  """True if the FD starts exactly at the beginning of a payout period."""
  if not calendar:
    return True
  return (s.is_month_end and (s.month - 3) % step == 0) or (s.day == 1 and (s.month - 1) % step == 0)


def schedule(f):
  """[(due_date, gross_interest)] for one FD."""
  s, m = pd.Timestamp(f["Start_Date"]), pd.Timestamp(f["Maturity_Date"])
  p, r = float(f["Principal"]), float(f["Rate"]) / 100
  closed = _text(f.get("Closed_Date"))
  if closed:
    m = min(m, pd.Timestamp(closed))
  if f["Payout_Mode"] == "Cumulative":  # quarterly compounding, paid at maturity
    return [(m, p * ((1 + r / 4) ** (4 * (m - s).days / 365) - 1))]
  step = {"Monthly": 1, "Quarterly": 3, "Annual": 12}[f["Payout_Mode"]]
  calendar = _basis(f) == BASES[1]
  if calendar:  # month / quarter / FY ends
    ends = [d for d in pd.date_range(s, m, freq="ME")
            if s < d < m and (d.month - 3) % step == 0]
  else:
    ends, i = [], 1
    while (d := s + pd.DateOffset(months=step * i)) < m:
      ends.append(d)
      i += 1
  flat = _flat(f)
  out, prev = [], s
  for n, d in enumerate(ends + [m]):
    amt = p * r * (d - prev).days / 365  # actual days: first / last part-periods
    if flat and d in ends and (n > 0 or _on_boundary(s, step, calendar)):
      amt = p * r * step / 12  # a full period: 5 lakh at 7% quarterly = 8,750
    out.append((d, amt))
    prev = d
  return out


def payouts(fds, first, last):
  rows = []
  for f in _with_owners(fds).to_dict("records"):
    past = [{**f, **t, "Closed_Date": ""} for t in _terms(f) if not t.get("Reinvested")]
    for f, due, amt in [(x, *d) for x in past + [f] for d in schedule(x)]:
      if first <= due <= last:
        rows.append({"Month": due.strftime("%Y-%m"), "Due": due, "Bank": f["Bank"],
                     "Account": re.sub(r"\D", "", str(f["Account_Number"]))[-4:],
                     "FD_Number": f["FD_Number"], "Issuer": f["Issuer"] or f["Bank"], "Mode": f["Payout_Mode"],
                     "Principal": f["Principal"], "Expected": round(amt, 2),
                     "Owners": f["Owners"], "Notes": f["Notes"]})
  return pd.DataFrame(rows, columns=["Month", "Due", "Bank", "Account", "FD_Number",
                                     "Issuer", "Mode", "Principal", "Expected", "Owners", "Notes"])


def _shift_early(led, dues, days=2):
  """A credit within `days` of a due date counts for that due date's month: before it
  (bank holidays) or after it (quarter-end interest credited on the 1st)."""
  by_acct = {}
  for x in dues.itertuples():
    by_acct.setdefault((x.Bank, x.Account), []).append(x.Due)
  led = led.copy()
  hit = led["Sub_Category"].isin(["FD Interest", "FD Principal / Maturity"])
  for i, r in led[hit].iterrows():
    d, due = pd.Timestamp(r["Date"]), by_acct.get((r["Bank"], r["Account"]), [])
    if any(x.strftime("%Y-%m") == d.strftime("%Y-%m") and abs((x - d).days) <= days
           for x in due):
      continue  # belongs to a payout due in its own month
    near = [x for x in due if abs((x - d).days) <= days]
    if near:
      led.at[i, "Month"] = min(near, key=lambda x: abs((x - d).days)).strftime("%Y-%m")
  return led


def reconcile(fds, ledger, first, last, tol):
  exp = payouts(fds, first, last)
  led = ledger.assign(Month=ledger["Date"].str[:7], Bank=ledger["Bank_Account"],
                      Account=ledger["Account_Number"].str.replace(r"\D", "", regex=True).str[-4:])
  led = _shift_early(led, payouts(fds, first - pd.Timedelta(days=5), last + pd.Timedelta(days=5)))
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
    if abs(r["Difference"]) <= r["Expected"] * 0.005:
      return "OK"
    # TDS withheld, with 1.5% slack for day-count and rounding differences
    tds = cs.load_config().get("fd", {}).get("tds_pct", 10)
    if r["Expected"] * (1 - tds / 100 - 0.015) <= r["Received"] < r["Expected"]:
      return "OK (after TDS)"
    if abs(r["Difference"]) <= r["Expected"] * tol / 100:
      return "OK"
    if r["Difference"] > 0:
      return "Excess"
    if r["Due"] >= pd.Timestamp(date.today()):
      return "Not due yet"
    return "Missing" if r["Received"] == 0 else "Short"

  out["Status"] = out.apply(status, axis=1) if len(out) else ""
  return out.sort_values(keys)


# ---------------- FD-wise ledger mapping ----------------
def _digits(number):
  """For narration matching: 'IOFor00123' and 'TD00123' both become '123'."""
  return re.sub(r"\D", "", _text(number)).lstrip("0")


def _named(issuer, text):
  """True if the narration names the non-bank issuer (ignoring Ltd / Company and spaces)."""
  name = " ".join(re.sub(r"\b(LTD|LIMITED|COMPANY|CO)\b\.?", "", _text(issuer).upper()).split())
  return len(name) >= 5 and name.replace(" ", "") in text.replace(" ", "")


def _fits(f, when, amount):
  """True if a payout of this FD matches the credit's date and amount (with or without TDS)."""
  return any(abs((due - pd.Timestamp(when)).days) <= 5 and .885 * exp <= amount <= 1.005 * exp
             for due, exp in schedule(f))


def match_fd(desc, bank, account, when, fds, amount=0):
  """(FD_Number, "") when exactly one FD fits the narration, else ("", reason)."""
  text = desc.upper()
  mine = fds[fds["Bank"] == bank]
  full = {_digits(n) for n in re.findall(r"\d{4,}", text)} - {""}
  hit = mine[mine["FD_Number"].map(_digits).isin(full)]
  if hit.empty:  # alphabetic FD numbers such as MIS or SCSS, as a whole word
    words = set(re.findall(r"[A-Z0-9]+", text))
    hit = mine[mine["FD_Number"].map(lambda n: not _digits(n) and _key(n) in words)]
  by_issuer = False
  if hit.empty:  # masked number such as XXX6603, else the issuer's name (no FD number given)
    tails = re.findall(r"X{2,}(\d{3,6})", text)
    if tails:
      hit = mine[mine["FD_Number"].map(_key).str.endswith(tuple(tails))]
    elif "Issuer" in mine:
      hit = mine[mine["Issuer"].map(lambda x: _named(x, text)).astype(bool)]
      by_issuer = not hit.empty
    if hit.empty and not tails:
      return "", "No matching FD number or issuer in narration"
    if by_issuer and len(hit) > 1:  # several FDs with this issuer: use the amount due
      fits = [i for i, f in hit.iterrows() if _fits(f, when, amount)]
      if fits:
        hit = hit.loc[fits]
    if len(hit) > 1:  # narrow by credit account, then by the FD's period
      for test in (lambda h: h["Account_Number"].str[-4:] == account[-4:],
                   lambda h: (h["Start_Date"] <= when) & (h["Status"] == "Active")):
        keep = test(hit)
        if keep.any():
          hit = hit[keep]
  if len(hit) == 1:
    return hit["FD_Number"].iloc[0], ""
  if hit.empty:
    return "", "No FD in the register ends with these digits"
  return "", "Could be any of " + ", ".join(hit["FD_Number"])


def map_ledger(fds, ledger):
  led = ledger[ledger["Sub_Category"].isin(["FD Interest", "FD Principal / Maturity"])]
  rows = []
  for r in led.to_dict("records"):
    number, why = match_fd(r["Description"], r["Bank_Account"], r["Account_Number"],
                           r["Date"], fds, r["Amount"])
    amt = {}
    for label, tag in (("Int_in_narration", "INT"), ("TDS", "TAX")):
      m = re.search(tag + r":\s*(\d[\d,]*(?:\.\d+)?)", r["Description"], re.I)
      amt[label] = float(m.group(1).replace(",", "")) if m else None
    rows.append({"FD_Number": number, "Reason": why, "Date": r["Date"],
                 "Bank": r["Bank_Account"], "Type": r["Sub_Category"],
                 "Credited": r["Amount"], **amt, "Description": r["Description"]})
  return pd.DataFrame(rows, columns=["FD_Number", "Reason", "Date", "Bank", "Type", "Credited",
                                     "Int_in_narration", "TDS", "Description"])

def _cum_interest(r, fds):
  """Interest inside a cumulative FD's maturity credit: credit minus that term's principal."""
  if r["Type"] != "FD Principal / Maturity":
    return 0.0
  hit = fds[(fds["Bank"] == r["Bank"]) & (fds["FD_Number"] == r["FD_Number"])]
  if hit.empty:
    return 0.0
  f = hit.iloc[0].to_dict()
  when = pd.Timestamp(r["Date"])
  terms = [{**f, **t, "Closed_Date": ""} for t in _terms(f)] + [f]  # earlier terms, then current
  for t in terms:
    if t["Payout_Mode"] != "Cumulative":
      continue
    end = pd.Timestamp(_text(t.get("Closed_Date")) or t["Maturity_Date"])
    if abs((end - when).days) <= 5:
      interest = float(r["Credited"]) - float(t["Principal"])
      if 0 < interest < 0.6 * float(t["Principal"]):  # sanity: a closure that returns only principal gives 0
        return round(interest, 2)
  return 0.0


def entries_tab(fds, fy):
  a, b = st.columns(2)
  first = a.date_input("From date", fy, key="map_from")
  last = b.date_input("To date", date.today(), key="map_to")
  led = _ledger()
  x = map_ledger(fds, led[led["Date"].between(str(first), str(last))])

  # Expected interest falling due in the period, per FD. This follows each FD's payout
  # mode and basis, its renewals (earlier terms) and its closed date.
  exp = payouts(fds, pd.Timestamp(first), pd.Timestamp(last))
  exp = exp.groupby(["Bank", "FD_Number"], as_index=False).agg(
      Expected_income=("Expected", "sum"))
  if x.empty and exp.empty:
    st.info("No FD credits or expected interest for this period.")
    return

  matched, rest = x[x["FD_Number"] != ""], x[x["FD_Number"] == ""]
  matched = matched.assign(Interest_in_maturity=[
  _cum_interest(r, fds) for r in matched.to_dict("records")])

  st.caption(f"{len(matched)} of {len(x)} FD credits matched to an FD.")
  
  show = ["Date", "Type", "Credited", "Interest_in_maturity", "Int_in_narration", "TDS", "Description"]

  keys = ["Bank", "FD_Number"]

  got = matched.assign(Interest=matched["Credited"].where(matched["Type"] == "FD Interest", 0)
                       + matched["Interest_in_maturity"])
  got = got.groupby(keys, as_index=False).agg(
      Entries=("Date", "count"), Interest_credited=("Interest", "sum"),
      Last_credit=("Date", "max"))
  total = got.merge(exp, on=keys, how="outer")
  total = total.merge(fds[keys + ["Status", "Principal", "Rate", "Payout_Mode"]],
                      on=keys, how="left")
  total["Entries"] = total["Entries"].fillna(0).astype(int)
  total["Last_credit"] = total["Last_credit"].fillna("")
  for c in ("Interest_credited", "Expected_income"):
    total[c] = total[c].astype(float).fillna(0).round(2)
  total["Difference"] = (total["Interest_credited"] - total["Expected_income"]).round(2)
  tds = cs.load_config().get("fd", {}).get("tds_pct", 10)
  total["Expected_after_TDS"] = (total["Expected_income"] * (1 - tds / 100)).round(2)
  total = total[keys + ["Status", "Principal", "Rate", "Payout_Mode", "Entries",
                        "Interest_credited", "Expected_income", "Difference",
                        "Last_credit"]].sort_values(keys).reset_index(drop=True)

  st.caption(f"Total expected Rs. {_inr(total['Expected_income'].sum())} | "
             f"credited Rs. {_inr(total['Interest_credited'].sum())} | "
             f"difference Rs. {_inr(total['Difference'].sum())}. "
             "Expected is gross, before TDS, and counts only payouts due in the period.")
  money = ["Principal", "Interest_credited", "Expected_income", "Difference"]
  st.dataframe(total.assign(**{c: total[c].map(_inr) for c in money},
                            Rate=total["Rate"].map(lambda r: "" if pd.isna(r) else f"{r:.2f}")),
               hide_index=True)
  st.download_button("Download CSV", total.to_csv(index=False),
                     f"fd_expected_vs_actual_{first}_{last}.csv", "text/csv")

  pick = st.selectbox("Ledger entries for FD", total.index, format_func=lambda i:
                      f"{total.at[i, 'Bank']} {total.at[i, 'FD_Number']}")
  one = matched[(matched["Bank"] == total.at[pick, "Bank"])
                & (matched["FD_Number"] == total.at[pick, "FD_Number"])]
  if one.empty:
    st.caption("No ledger entries matched to this FD in the period.")
  else:
    st.dataframe(one.sort_values("Date")[show], hide_index=True)
  if len(rest):
    with st.expander(f"Unmatched entries ({len(rest)})"):
      st.dataframe(rest.sort_values("Date")[["Bank", "Reason", *[c for c in show if c in rest.columns]]],
                  hide_index=True)

# ---------------- UI ----------------
def maturing_panel():
  """FD tab: FDs maturing this month (and overdue ones), with renewal."""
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
  st.dataframe(_with_owners(due).assign(Rate=due["Rate"].map("{:.2f}".format))[["Bank", "Issuer", "FD_Number", "Owners", "Maturity_Date", "Principal",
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
    st.caption(f"Renews under the same number, {old['FD_Number']}.")
    p = st.number_input("Principal", value=principal, key=k + "p")
    rate = st.number_input("Rate %", value=float(old["Rate"]), step=0.05, key=k + "r")
    s = st.date_input("Start date", value=start, key=k + "s")
    m = st.date_input("Maturity date", value=start + pd.DateOffset(years=1), key=k + "m")
    mode = st.selectbox("Payout mode", MODES, MODES.index(old["Payout_Mode"]), key=k + "o")
    basis = st.selectbox("Payout basis", BASES,
                         BASES.index(_basis(old.to_dict())), key=k + "b")

    owners = st.multiselect("Owners (first is primary)", owner_names(),
                            [old[c] for c in OWNER_COLS if old[c] in owner_names()],
                            max_selections=3, key=k + "w")
    notes = st.text_input("Notes", value=str(old["Notes"]), key=k + "t")
    c1, c2 = st.columns(2)
    if c1.button("Save renewal", type="primary"):
      new = {**old.to_dict(), "Principal": p, "Rate": rate, "Start_Date": str(s),
             "Maturity_Date": str(m), "Payout_Mode": mode, "Payout_Basis": basis,
             "Status": "Active", "Closed_Date": "", "Notes": notes,
             **dict(zip(OWNER_COLS, (owners + ["", "", ""])[:3]))}
      good, errors = clean(pd.DataFrame([new]))
      if str(s) < old["Maturity_Date"]:
        errors.append("Start date cannot be before the current maturity date")
      if errors:
        st.error("; ".join(errors))
      else:
        row = roll(old.to_dict(), good.iloc[0].to_dict())
        save(pd.concat([fds.drop(index=i), pd.DataFrame([row], index=[i])]).sort_index())
        st.session_state.pop("recon", None)
        st.rerun()
    if c2.button("Credited back: mark Closed/Matured"):
      fds.at[i, "Status"] = CLOSED
      fds.at[i, "Closed_Date"] = old["Maturity_Date"]
      save(fds)
      st.rerun()


def page_fd():
  st.header("Fixed deposits")
  fds = load_fds()
  cal, due, rec, ent, edit, up = st.tabs(["Interest calendar", "Maturing this month", "Reconcile",
                                        "FD-wise entries", "Edit FDs", "Upload Excel"])
  today = date.today()
  fy = date(today.year - (today.month < 4), 4, 1)
  tol = cs.load_config().get("fd", {}).get("tolerance_pct", 10.5)

  with cal:
    first = pd.Timestamp(st.date_input("12 months starting", fy)).replace(day=1)
    x = payouts(fds[fds["Status"] == "Active"], first, first + pd.DateOffset(months=12, days=-1))
    if x.empty:
      st.info("No interest expected in this period.")
    else:
      pv = x.pivot_table(index=["Bank", "Account"], columns="Month", values="Expected",
                         aggfunc="sum", fill_value=0, margins=True, margins_name="Total")
      st.caption("Active FDs only. Gross expected interest (before TDS), by credit account (last 4 digits).")
      st.dataframe(pv.map(_inr))
      month = st.selectbox("FD-wise detail for", sorted(x["Month"].unique()))
      st.dataframe(x[x["Month"] == month].drop(columns=["Month", "Principal"]), hide_index=True)

  with due:
    maturing_panel()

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
      view = res if show_all else res[~res["Status"].isin(["OK", "OK (after TDS)", "Not due yet"])]
      if view.empty:
        st.success("No discrepancies.")
      else:
        money = {c: view[c].map(_inr) for c in ("Expected", "Received", "Difference")}
        st.dataframe(view.assign(**money).drop(columns="Due"), hide_index=True)
        st.download_button("Download CSV", view.to_csv(index=False), "fd_reconciliation.csv")

  with ent:
    entries_tab(fds, fy)

  with edit:
    register_tab(fds)

  with up:
    upload_tab(fds)


def _day(v):
  d = _date(v)
  return None if pd.isna(d) else d.date()


@st.dialog("Fixed deposit", width="large")
def fd_dialog(number):
  """Add (number is None) or edit one FD."""
  load_fds.clear()
  fds = load_fds()
  hit = fds.index[fds["FD_Number"] == number]
  old = fds.loc[hit[0]].to_dict() if len(hit) else {}
  get = lambda c, d="": old.get(c) if _text(old.get(c)) else d
  banks = list(cs.load_config()["bank_mappings"])
  pick = lambda label, opts, v: st.selectbox(label, opts, opts.index(v) if v in opts else 0)
  t = {}
  a, b = st.columns(2)
  with a:
    t["FD_Number"] = st.text_input("FD / receipt number", get("FD_Number"))
    t["Issuer"] = st.text_input(
        "Non-bank issuer (blank for a bank FD)", get("Issuer"),
        help="e.g. " + ", ".join(issuers()))
    
    cur = _bank(get("Bank")) if get("Bank") else None
    t["Bank"] = st.selectbox("Bank (linked bank where interest is credited)", banks,
                             banks.index(cur) if cur in banks else None,
                             placeholder="Select bank")
    t["Account_Number"] = st.text_input("Linked account number", get("Account_Number"))
    t["Principal"] = st.number_input("Principal", 0.0, value=float(get("Principal", 0)))
    t["Rate"] = st.number_input("Rate %", 0.0, 25.0, float(get("Rate", 0)), 0.05)
    st.caption("To renew, enter the new dates, principal and rate. The number stays.")
  with b:
    t["Start_Date"] = st.date_input("Start date", _day(get("Start_Date")),
                                    min_value=date(2000, 1, 1), max_value=date(2060, 12, 31),
                                    format="DD/MM/YYYY")
    t["Maturity_Date"] = st.date_input("Maturity date", _day(get("Maturity_Date")),
                                       min_value=date(2000, 1, 1), max_value=date(2060, 12, 31),
                                       format="DD/MM/YYYY")
    
    t["Payout_Mode"] = pick("Payout mode", MODES, get("Payout_Mode"))
    default_basis = (_basis({**old, "Bank": t["Bank"], "Issuer": t["Issuer"]})
                     if old else _default_basis(t["Bank"], t["Issuer"]))
    t["Payout_Basis"] = st.selectbox("Payout basis", BASES, BASES.index(default_basis))
    st.caption("Defaults to quarter end for SBI and SACO bank FDs. Change it for any FD "
               "that pays differently.")

    
    t["Status"] = pick("Status", STATUSES, get("Status"))
    t["Closed_Date"] = st.date_input(
        "Closed / credited back on (only if closed)", _day(get("Closed_Date")),
        min_value=date(2000, 1, 1), max_value=date(2060, 12, 31), format="DD/MM/YYYY")
    owners = st.multiselect("Owners (first is primary)", owner_names(),
                            [old[c] for c in OWNER_COLS if old.get(c) in owner_names()],
                            max_selections=3)
    t["Notes"] = st.text_input("Notes", get("Notes"))
  t.update(zip(OWNER_COLS, (owners + ["", "", ""])[:3]))
  others = fds.drop(index=hit[:1])
  if st.button("Save", type="primary"):
    good, errors = clean(pd.DataFrame([t]))
    if _key(t["FD_Number"]) in set(others["FD_Number"].map(_key)):
      errors.append("That FD / receipt number already exists")
    if errors or good.empty:
      st.error("; ".join(errors) or "Enter the FD number.")
    else:
      row = {**good.iloc[0].to_dict(), "Renewed_From": _text(old.get("Renewed_From"))}
      row = roll(old, row) if old else row
      at = hit[0] if old else len(fds)
      save(pd.concat([others, pd.DataFrame([row], index=[at])]).sort_index())
      st.session_state.pop("recon", None)
      st.rerun()
  if old and st.checkbox("This entry was a mistake") and st.button("Delete permanently"):
    save(others)
    st.session_state.pop("recon", None)
    st.rerun()


@st.dialog("Delete FD?")
def delete_dialog(number):
  load_fds.clear()
  fds = load_fds()
  st.warning(f"This will permanently delete FD {number}, including its earlier terms. "
             "For an FD that has really closed, set its status to Closed/Matured instead.")
  a, b = st.columns(2)
  if a.button("Yes, delete this FD", type="primary"):
    save(fds[fds["FD_Number"] != number])
    st.session_state.pop("recon", None)
    st.session_state["fd_grid_n"] = st.session_state.get("fd_grid_n", 0) + 1
    st.rerun()
  if b.button("Cancel"):
    st.rerun()


def register_tab(fds):
  c1, c3, c2 = st.columns([1, 1.3, 2.7])
  add = c1.button("Add new FD", type="primary")
  delete = c3.button("Delete selected FD")
  show_closed = c2.toggle("Show Closed/Matured FDs")
  view = fds if show_closed else fds[fds["Status"] == "Active"]
  st.caption("Double-click a row to edit it. Tick a row to delete it.")
  with st.expander("Change linked bank for several FDs"):
    labels = {r.FD_Number: f"{r.Bank} | {r.Issuer or '-'} | {r.FD_Number}"
              for r in fds.itertuples()}
    chosen = st.multiselect("FDs", list(labels), format_func=labels.get, key="bulk_fds")
    bank = st.selectbox("Set linked bank to", list(cs.load_config()["bank_mappings"]),
                        key="bulk_bank")
    acct = st.text_input("Linked account number (leave blank to keep)", key="bulk_acct")
    if st.button("Apply to selected FDs", disabled=not chosen):
      fds = fds.copy()
      for i in fds.index[fds["FD_Number"].isin(chosen)]:
        fds.at[i, "Bank"] = bank
        if acct.strip():
          fds.at[i, "Account_Number"] = acct.strip()
        terms = _terms(fds.loc[i])  # earlier terms must follow, or old months still mismatch
        for t in terms:
          t["Bank"] = bank
          if acct.strip():
            t["Account_Number"] = acct.strip()
        fds.at[i, "Past_Terms"] = json.dumps(terms, default=float) if terms else ""
      save(fds)
      st.session_state.pop("recon", None)
      st.rerun()
  
  n = st.session_state.setdefault("fd_grid_n", 0)
  number, selected = None, None
  if view.empty:
    st.info("No FDs to show.")
  else:
    data = _with_owners(view).assign(Rate=view["Rate"].map("{:.2f}".format))
    # (field, header, width); widths are kept tight to avoid sideways scrolling
    spec = [("FD_Number", "FD number", 135), ("Bank", "Bank", 70), ("Issuer", "Issuer", 100),
            ("Account_Number", "Account", 135), ("Principal", "Principal", 90),
            ("Rate", "Rate %", 70), ("Start_Date", "Start", 95),
            ("Maturity_Date", "Maturity", 95), 
            ("Payout_Mode", "Payout", 90), ("Payout_Basis", "Basis", 110),
            ("Owners", "Owners", 160), ("Notes", "Notes", 120)]
    if not data["Issuer"].any():
      spec = [x for x in spec if x[0] != "Issuer"]
    if show_closed:
      spec = [("Status", "Status", 110), *spec, ("Closed_Date", "Closed on", 95)]
    cols = [x[0] for x in spec]
    grid = AgGrid(
        data[cols], key=f"fd_grid_{n}", update_on=["selectionChanged", "rowDoubleClicked"],
        height=450,
        gridOptions={
            "columnDefs": [{"field": f, "headerName": h, "width": w, "tooltipField": f}
                           for f, h, w in spec],
            "defaultColDef": {"sortable": True, "filter": True, "resizable": True},
            "rowSelection": {"mode": "singleRow", "enableClickSelection": True}},
        custom_css={".ag-cell, .ag-header-cell": {"padding-left": "6px !important",
                                                  "padding-right": "6px !important",
                                                  "font-size": "12px"}})
    rows = grid.selected_rows
    if rows is not None and len(rows):
      selected = pd.DataFrame(rows)["FD_Number"].iloc[0]
    event = grid.event_data or {}
    if event.get("type") == "rowDoubleClicked":
      st.session_state["fd_open"] = event["data"]["FD_Number"]
      st.session_state["fd_grid_n"] = n + 1  # fresh grid, so the popup opens once
      st.rerun()
  number = st.session_state.pop("fd_open", None)
  if delete:
    if selected is None:
      st.warning("Tick the FD you want to delete first.")
    else:
      delete_dialog(selected)
  elif number is not None:
    fd_dialog(number)
  elif add:
    fd_dialog(None)


def upload_tab(fds):
  f = st.file_uploader("Your current FD list", type=["xlsx", "xls", "csv"])
  if not f:
    return
  header = st.number_input("Header row number", 1, 50, 1) - 1
  if f.name.lower().endswith(".csv"):
    raw = pd.read_csv(f, header=header, dtype=str)
  else:
    book = pd.ExcelFile(f, engine="calamine")
    raw = book.parse(st.selectbox("Sheet", book.sheet_names), header=header)
  raw.columns = [str(c).strip() for c in raw.columns]
  hints = {"FD_Number": "receipt|deposit no|fd", "Bank": "bank",
           "Issuer": "issuer|institution|company", "Account_Number": "a/?c|account",
           "Principal": "principal|amount", "Rate": "rate|roi|%", "Start_Date": "start|open|from",
           "Maturity_Date": "matur|due",
           "Payout_Mode": "mode|frequency|interest pay|payout(?!.*basis)",
           "Payout_Basis": "basis|quarter",
           "Notes": "note|remark", "Status": "status", "Closed_Date": "clos",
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
  # an older list must not overwrite a renewed FD with an earlier term
  past = {(_key(r["FD_Number"]), t["Start_Date"])
          for r in fds.to_dict("records") for t in _terms(r)}
  if len(good):
    good = good[[(_key(r.FD_Number), r.Start_Date) not in past for r in good.itertuples()]]
  known = set(fds["FD_Number"].map(_key))
  updates = sum(_key(x) in known for x in good["FD_Number"])
  st.caption(f"{len(good) - updates} new, {updates} already in the register (updated, not "
             f"duplicated), {len(errors)} with problems.")
  if st.button(f"Import {len(good)} FD(s)", type="primary", disabled=good.empty):
    merged = fds.to_dict("records")
    pos = {_key(r["FD_Number"]): i for i, r in enumerate(merged)}
    cols = set(mapping) - {"FD_Number"}
    if cols & set(OWNER_COLS):
      cols |= set(OWNER_COLS)
    for r in good.to_dict("records"):
      i = pos.get(_key(r["FD_Number"]))
      if i is None:
        merged.append(r)
      else:  # only mapped columns change; Status only if mapped
        # a blank closed date in the file never erases one already in the register
        merged[i] = roll(merged[i], {**merged[i], **{
            c: r[c] for c in cols if c != "Closed_Date" or r[c]}})
        if merged[i]["Status"] == "Active":
          merged[i]["Closed_Date"] = ""
    save(pd.DataFrame(merged, columns=COLS))
    st.success("Imported.")
