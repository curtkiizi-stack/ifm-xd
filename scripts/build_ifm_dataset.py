#!/usr/bin/env python3
"""
Build a Power BI-ready dataset from the hidden "IFM Data" sheet of every monthly
IFM Report workbook.

Input : a zip of monthly workbooks named "MM.YYYY IFM Report.xlsx"
        (or a folder containing them).
Output: <out>/IFM_PowerBI_Dataset.xlsx  - one Excel Table per sheet (Power BI picks
                                          these up by table name)
        <out>/csv/<Table>.csv           - the same tables as UTF-8 CSV

Tables
  DimSecurity      one row per security: Asset Class, Sector, Risk Rating, ACPI Risk Score...
  FactHoldings     every holding row from every month (cleaned), keyed to DimSecurity/DimFund
  DimFund          standardised fund names / codes
  DimRiskRating    risk rating scale with sort order (old "Moderate" labels mapped)
  DimReportPeriod  one row per monthly report processed
  DataQualityLog   every cleaning action and every issue found in the source
  DataDictionary   column definitions

Usage
  python3 scripts/build_ifm_dataset.py [--src OneDrive_1_11-30-2026.zip] [--out powerbi_dataset]

Requires: openpyxl, pandas
"""
from __future__ import annotations

import argparse
import calendar
import datetime as dt
import io
import re
import zipfile
from collections import Counter, defaultdict
from pathlib import Path

import openpyxl
import pandas as pd
from openpyxl.styles import Alignment, Font, PatternFill
from openpyxl.utils import get_column_letter
from openpyxl.worksheet.table import Table, TableStyleInfo

SHEET = "IFM Data"

# --------------------------------------------------------------------------------------
# Reference data
# --------------------------------------------------------------------------------------
# Fund Short Name = the fund's tab name in the report. Fund Name / Fund Code = Summary sheet.
# Source variants = every spelling seen in the "Fund" column of the IFM Data sheet.
FUNDS = [
    # short name,          official fund name,                               fund code,          source variants
    ("ACPI Strat Growth",  "ACPI Strategic Growth Fund",                     "ALP350",           ["ACPI Strat Growth", "ACPI Strategic Growth Fund"]),
    ("ACPI Strat Income",  "ACPI Strategic Income Fund",                     "ALP360",           ["ACPI Strat Income", "ACPI  Strategic Income Fund", "ACPI Strategic Income Fund"]),
    ("Artemis",            "The Artemis Fund",                               "ALP100",           ["Artemis"]),
    ("Bearing",            "The Bearing Fund",                               "ALP1730",          ["Bearing"]),
    ("Birchpoint Foundation", "Birchpoint Foundation Portfolio",             "ALP2000/ALP2000C", ["Birchpoint Foundation"]),
    ("Birchpoint Pillar",  "Birchpoint Pillar Portfolio",                    "ALP2001/ALP2001C", ["Birchpoint Pillar"]),
    ("Cactus",             "Cactus Fund",                                    "ALP1091",          ["Cactus", "Cactus Fund"]),
    ("Cedar Rock Equity",  "Cedar Rock Equity Fund",                         "ALP1300",          ["Cedar Rock Equity"]),
    ("EBF",                "Equilibrium Balanced Fund",                      "ALP201",           ["Equilibrium", "Equilibrium Balanced Fund"]),
    ("Gilpin",             "Gilpin Fund",                                    "ALP1090",          ["Gilpin", "Gilpin Fund"]),
    ("Global Core",        "Global Core Portfolio",                          "ALP1170",          ["Global Core", "Global Core Portfolio"]),
    ("Global Explore",     "Global Explore Portfolio",                       "ALP1171",          ["Global Explore", "Global Explore Portfolio"]),
    ("GWPEF",              "Group Wealth Premium Equity Fund",               "ALP1400",          ["GWPEF", "Group Wealth Premium Equity Fund"]),
    ("GWPFI",              "Group Wealth Premium Fixed Income Fund",         "ALP1410",          ["GWPFI", "Group Wealth Premium Fixed Income Fund"]),
    ("Harbourline Div Eq", "Harbourline Diversified Equity Fund",            "ALP250",           ["Harbourline Equity", "Harbourline Diversified Equity Fund"]),
    ("Harbourline Income", "Harbourline Income Fund",                        "ALP255",           ["Harbourline Income", "Harbourline Income Fund"]),
    ("ICE",                "Inclusive Concentrated Equity (ICE) Fund",       "ALP1150",          ["ICE", "Inclusive Concentrated Equity ICE Fund"]),
    ("IFCPW",              "IFCPW Core Growth & Income Pooled Fund",         "ALP401",           ["IFCPW", "IFCPW Core Growth  Income Pooled Fund"]),
    ("InnovaDD",           "Innova Dedicated Defensive Pool",                "ALP1710",          ["Innova DD", "Innova Dedicated Defensive Pool"]),
    ("InnovaEGP",          "Innova Enhanced Growth Pool IFM",                "ALP1720",          ["Innova EGP", "Innova Enhanced Growth Pool IFM"]),
    ("InnovaTAA",          "Innova Tactical Asset Allocation Pooled Fund",   "ALP1093",          ["Innova TAA", "Innova Tactical Asset Allocation Pooled Fund"]),
    ("Orion",              "The Orion Fund",                                 "ALP1180/ALP1181",  ["Orion", "The Orion Fund"]),
    ("Prosperity",         "Prosperity Private Wealth Fund",                 "ALP1092/ALP1096",  ["Prosperity", "Prosperity Private Wealth Fund"]),
    ("PWG",                "Purewealth Growth Fund",                         "ALP1190",          ["PWG", "Purewealth Growth Fund"]),
    ("PWI",                "PureWealth Income Fund",                         "ALP1200",          ["PWI", "Purewealth Income fund"]),
    ("SWM CG",             "SWM Core Growth Fund",                           "ALP1700",          ["SWM", "SWM Core Growth Fund"]),
    ("Tier One",           "Tier One Investments Fund",                      "ALP300",           ["Tier One", "TIER One Investments Fund"]),
    ("Up Income",          "Up Diversified Income Fund",                     "ALP1500",          ["Up Diversified Income Fund"]),
    ("VFI",                "Veritable Foundation Income Portfolio",          "ALP1094/C",        ["VFI", "Veritable Foundation Income Portfolio"]),
    ("VPG",                "Veritable Pillar Growth Portfolio",              "ALP1095/C",        ["VPG", "Veritable Pillar Growth Portfolio"]),
]
FUND_LOOKUP = {}
for short, name, code, variants in FUNDS:
    for v in variants:
        FUND_LOOKUP[re.sub(r"\s+", " ", v).strip().upper()] = short

# Risk rating scale. Jan-Jun 2026 reports used "Moderate" wording, Jul 2026 onward "Medium".
RISK_SCALE = [
    # standard label, sort, source labels mapped to it,                     typical ACPI score
    ("Low",         1, ["Low"],                                             10),
    ("Low-Medium",  2, ["Low-Medium", "Moderate-Low"],                      30),
    ("Medium",      3, ["Medium", "Moderate"],                              50),
    ("Medium-High", 4, ["Medium-High", "Medium-high", "Moderate-High"],     70),
    ("High",        5, ["High"],                                            90),
    ("Not Rated",   6, ["0", "(blank)"],                                    None),
]
RISK_MAP = {src.upper(): std for std, _, srcs, _ in RISK_SCALE for src in srcs}
RISK_SORT = {std: s for std, s, _, _ in RISK_SCALE}

# Tickers that the source uses for two different securities. The security first held under
# the ticker keeps the plain symbol as its key; the other one gets a suffixed key.
# Rules use price where the June 2026 security names are known to be wrong.
def collision_key(symbol: str, name: str, price) -> str | None:
    s, n = symbol.upper(), (name or "").upper()
    p = price if isinstance(price, (int, float)) else None
    if s == "CASH" and p is not None and abs(p - 1) < 1e-9:
        return "CASH (BALANCE)"           # generic cash balance vs Global X HISA ETF (ticker CASH, ~$50)
    if s == "T" and "AT&T" in n:
        return "T (AT&T)"                 # AT&T (NYSE: T) vs TELUS (TSX: T)
    if s == "ZTS" and "BMO" in n:
        return "ZTS (BMO)"                # BMO Short-Term US Treasury ETF (TSX: ZTS) vs Zoetis (NYSE: ZTS)
    if s == "SAP" and p is not None and p < 100:
        return "SAP (SAPUTO)"             # Saputo (TSX: SAP, ~$40) vs SAP SE ADR (~$250+)
    if s == "TCOM" and p is not None and p < 20:
        return "TCOM (TD)"                # TD Alt Commodities Pool ETF (~$10) vs Trip.com ADR (~$55+)
    return None

REVIEW_NOTES = {
    "CASH (BALANCE)": "Generic cash balance. Source labels it 'Cash'/'CASH', which collides with the Global X High Interest Savings ETF ticker CASH (Power BI keys are case-insensitive), so it has its own key.",
    "CASH":           "Global X High Interest Savings ETF (ticker CASH). Cash balances use key 'CASH (BALANCE)'. Jun 2026 report shows the name as 'CASH'.",
    "T":              "Ticker T is also used for AT&T in the source (see key 'T (AT&T)'). Both share one classification in the source lookup.",
    "T (AT&T)":       "Ticker shared with TELUS (T). Classification is inherited from the source's single lookup row for 'T' (Media / Medium-High / 70); please confirm.",
    "ZTS":            "Ticker ZTS is also used for BMO Short-Term US Treasury ETF in the source (see key 'ZTS (BMO)').",
    "ZTS (BMO)":      "LIKELY MISCLASSIFIED: BMO Short-Term US Treasury ETF inherits Zoetis's classification (Stock / Healthcare / Medium-High) because both use ticker ZTS. Expected: ETF / Fixed Income ETF.",
    "SAP":            "Ticker SAP is also used for Saputo Inc in the source (see key 'SAP (SAPUTO)').",
    "SAP (SAPUTO)":   "LIKELY MISCLASSIFIED: Saputo Inc inherits SAP SE's classification (Technology) because both use ticker SAP. Expected sector: Consumer Staples. Jun 2026 report mislabels it 'SAP AG-SPONSORED ADR'.",
    "TCOM":           "Ticker TCOM is also used for TD Alternative Commodities Pool ETF in the source (see key 'TCOM (TD)').",
    "TCOM (TD)":      "LIKELY MISCLASSIFIED: TD Alternative Commodities Pool ETF inherits Trip.com's classification (Stock / Consumer Discretionary) because both use ticker TCOM. Expected: ETF or Liquid Alt / Commodities. Jun 2026 report mislabels it 'TRIP COM GROUP'.",
    "XHB":            "LIKELY MISCLASSIFIED: iShares Hybrid Bond Index ETF (TSX: XHB) is classified Specialty Equity ETF / High / 90, which matches the US SPDR S&P Homebuilders ETF that shares the ticker. Jun 2026 report mislabels it 'SPDR S&P HOMEBUILDERS ETF'. Expected: Fixed Income ETF.",
    "AXC2043":        "Jun 2026 report names this position 'PULIS REAL ESTATE LP 2 SERIES F'; same quantity/price as Lankin Real Estate Growth LP in every other month, so treated as a name error.",
    "BMO71213":       "LIKELY MISCLASSIFIED: BMO Concentrated Global Equity Fund is in sector 'Fixed Income Mutual Fund'. Expected: Equity Mutual Fund.",
    "SUN407":         "LIKELY MISCLASSIFIED: Sun Life Money Market Fund (Cash Equivalents) is rated Medium-High (source 'Moderate-High'). Expected: Low.",
    "ARX":            "Possible rating error: ARC Resources (Energy producer) is rated Low (last held Mar 2026); most stocks are Medium or higher.",
    "CUSIPG16234109": "Same security as BBU.UN (Brookfield Business Partners LP units, when issued) but sector is Financials here vs Industrials on BBU.UN.",
}


# --------------------------------------------------------------------------------------
# Helpers
# --------------------------------------------------------------------------------------
def clean_text(v):
    if v is None:
        return None
    s = str(v).replace("�", "")                      # stray replacement chars in source names
    s = "".join(ch for ch in s if ch.isprintable() or ch.isspace())
    s = re.sub(r"\s+", " ", s).strip()
    return s or None


def to_num(v):
    if v is None or v == "":
        return None
    if isinstance(v, (int, float)):
        return float(v)
    try:
        return float(str(v).replace(",", "").replace("$", ""))
    except ValueError:
        return None


def month_end(year: int, month: int) -> dt.date:
    return dt.date(year, month, calendar.monthrange(year, month)[1])


def liquidity_label(v):
    """Return (label, days)."""
    if v is None:
        return None, None
    if isinstance(v, (int, float)):
        d = int(v)
        return ("Same Day" if d == 0 else f"{d} Day" + ("" if d == 1 else "s")), d
    s = clean_text(v)
    return {"Maturity": "At Maturity"}.get(s, s), None


def yes_no(v):
    s = clean_text(v)
    if s is None:
        return None
    return {"YES": "Yes", "Y": "Yes", "NO": "No", "N": "No"}.get(s.upper(), s)


# --------------------------------------------------------------------------------------
# Extract
# --------------------------------------------------------------------------------------
def iter_workbooks(src: Path):
    pat = re.compile(r"(\d{2})\.(\d{4}) IFM Report\.xlsx$", re.I)
    if src.is_dir():
        for p in sorted(src.iterdir()):
            m = pat.search(p.name)
            if m:
                yield p.name, int(m.group(2)), int(m.group(1)), p.read_bytes()
    else:
        with zipfile.ZipFile(src) as z:
            for name in sorted(z.namelist()):
                m = pat.search(name)
                if m:
                    yield Path(name).name, int(m.group(2)), int(m.group(1)), z.read(name)


HEADER_ALIASES = {
    "FUND": "fund", "SECURITY": "security", "SYMBOL": "symbol", "CURRENCY": "currency",
    "QUANTITY": "quantity", "MARKET PRICE": "price", "MARKET VALUE ($CAD)": "mv",
    "WEIGHT": "weight", "ASSET CLASS": "asset_class", "RISK RATING": "risk_rating",
    "LIQUIDITY": "liquidity", "ACPI RISK": "acpi", "SECTOR": "sector",
    "QUALIFIED INVESTMENT?": "qualified", "GATED?": "gated",
}


def extract(src: Path, log):
    rows, periods = [], []
    for fname, year, month, blob in iter_workbooks(src):
        wb = openpyxl.load_workbook(io.BytesIO(blob), data_only=True, read_only=False)
        ws = wb[SHEET]
        it = ws.iter_rows(values_only=True)
        header = next(it)
        cols = {}
        for i, h in enumerate(header):
            key = HEADER_ALIASES.get(clean_text(h).upper() if h else "")
            if key and key not in cols:
                cols[key] = i
        missing = [k for k in ("fund", "symbol", "asset_class", "sector", "risk_rating", "acpi") if k not in cols]
        if missing:
            raise SystemExit(f"{fname}: missing columns {missing}")
        for k in ("qualified", "gated"):
            if k not in cols:
                log("Missing column", f"{year}-{month:02d}", None, None,
                    f"Source sheet has no '{'Qualified Investment?' if k == 'qualified' else 'Gated?'}' column.",
                    "Left blank for this month.", None)
        n_rows = n_blank = 0
        for r_idx, r in enumerate(it, start=2):
            rec = {k: (r[i] if i < len(r) else None) for k, i in cols.items()}
            if all(rec.get(k) is None for k in ("security", "symbol", "quantity", "mv")):
                if rec.get("fund") is not None:
                    n_blank += 1
                    log("Blank row removed", f"{year}-{month:02d}", clean_text(rec["fund"]), None,
                        f"Row {r_idx} has a fund name but no security, symbol, quantity or value.",
                        "Row dropped.", 1)
                continue
            rec.update(src_file=fname, src_row=r_idx, year=year, month=month)
            rows.append(rec)
            n_rows += 1
        periods.append({
            "Report Date": month_end(year, month),
            "Report Period": f"{year}-{month:02d}",
            "Report Month": dt.date(year, month, 1).strftime("%b %Y"),
            "Source File": fname,
            "IFM Data Sheet Hidden": "Yes" if ws.sheet_state != "visible" else "No",
            "Holding Rows": n_rows,
        })
    return rows, periods


# --------------------------------------------------------------------------------------
# Transform
# --------------------------------------------------------------------------------------
def build(src: Path):
    dq = []

    def log(category, period, fund, key, desc, action, n):
        if fund:
            fund = FUND_LOOKUP.get(re.sub(r"\s+", " ", fund).strip().upper(), fund)
        dq.append({"Category": category, "Report Period": period, "Fund": fund, "Security Key": key,
                   "Description": desc, "Action Taken": action, "Rows Affected": n})

    raw, periods = extract(src, log)
    periods.sort(key=lambda p: p["Report Date"])
    have = {(p["Report Date"].year, p["Report Date"].month) for p in periods}
    y0, m0 = min(have)
    y1, m1 = max(have)
    y, m = y0, m0
    while (y, m) <= (y1, m1):
        if (y, m) not in have:
            log("Missing report", f"{y}-{m:02d}", None, None,
                f"No '{m:02d}.{y} IFM Report.xlsx' in the source; this month has no holdings.",
                "None - add the file and re-run.", None)
        y, m = (y + 1, 1) if m == 12 else (y, m + 1)

    # ---- backfill missing symbols from same security name elsewhere -----------------
    name_to_sym = defaultdict(Counter)
    for r in raw:
        if r.get("symbol"):
            name_to_sym[clean_text(r["security"]).upper()][clean_text(r["symbol"])] += 1
    for r in raw:
        if not clean_text(r.get("symbol")):
            cands = name_to_sym.get(clean_text(r["security"]).upper())
            period = f"{r['year']}-{r['month']:02d}"
            if cands and len(cands) == 1:
                sym = next(iter(cands))
                r["symbol"] = sym
                log("Missing symbol backfilled", period, clean_text(r["fund"]), sym,
                    f"Symbol blank for '{clean_text(r['security'])}'.",
                    f"Filled with '{sym}' - the only symbol used for this exact security name in other months.", 1)
            else:
                r["symbol"] = "UNKNOWN"
                log("Missing symbol", period, clean_text(r["fund"]), None,
                    f"Symbol blank for '{clean_text(r['security'])}' and could not be inferred.",
                    "Symbol set to 'UNKNOWN'.", 1)

    # ---- row-level cleaning ----------------------------------------------------------
    fact = []
    unmapped_funds = Counter()
    june_fix = Counter()
    risk_src_counter = Counter()
    for r in raw:
        period = f"{r['year']}-{r['month']:02d}"
        fund_raw = clean_text(r["fund"])
        fund = FUND_LOOKUP.get(fund_raw.upper()) if fund_raw else None
        if fund is None:
            unmapped_funds[fund_raw] += 1
            fund = fund_raw
        symbol = clean_text(r["symbol"])
        name = clean_text(r["security"])
        price = to_num(r.get("price"))
        qty = to_num(r.get("quantity"))
        mv = to_num(r.get("mv"))
        asset = clean_text(r.get("asset_class"))

        # Jun 2026: bond/GIC prices were reported per $1 of par instead of per $100.
        if (r["year"], r["month"]) == (2026, 6) and asset in ("Bond", "GIC") and price is not None and 0 < price < 5:
            if qty and mv and abs(qty * price - mv) <= max(1.0, abs(mv) * 1e-6):
                price = round(price * 100, 6)
                june_fix[fund] += 1

        key = collision_key(symbol, name, price) or symbol.upper()

        rr_src = r.get("risk_rating")
        rr_src_s = "(blank)" if rr_src is None else clean_text(rr_src)
        risk_src_counter[rr_src_s] += 1
        rr = RISK_MAP.get(rr_src_s.upper())
        if rr is None:
            raise SystemExit(f"Unmapped risk rating {rr_src!r} in {r['src_file']} row {r['src_row']}")

        acpi = to_num(r.get("acpi"))
        acpi = int(acpi) if acpi not in (None, 0) else None

        liq_label, liq_days = liquidity_label(r.get("liquidity"))

        fact.append({
            "Report Date": month_end(r["year"], r["month"]),
            "Report Period": period,
            "Fund Short Name": fund,
            "Security Key": key,
            "Symbol": symbol,
            "Reported Security Name": name,
            "Currency": clean_text(r.get("currency")),
            "Quantity": qty,
            "Market Price": price,
            "Market Value CAD": mv,
            "Weight": to_num(r.get("weight")),
            "Reported Asset Class": asset,
            "Reported Sector": clean_text(r.get("sector")),
            "Reported Risk Rating": rr,
            "Reported Risk Rating Sort": RISK_SORT[rr],
            "Reported Risk Rating Original": None if rr_src is None else str(rr_src_s),
            "Reported ACPI Risk Score": acpi,
            "Qualified Investment": yes_no(r.get("qualified")),
            "Gated": yes_no(r.get("gated")),
            "Source File": r["src_file"],
            "Source Row": r["src_row"],
            "_liq_label": liq_label,
            "_liq_days": liq_days,
            "_fund_raw": fund_raw,
        })

    if unmapped_funds:
        for f, n in unmapped_funds.items():
            log("Unmapped fund", None, f, None, f"Fund name '{f}' is not in the fund reference list.",
                "Used as-is; add it to FUNDS in the build script.", n)

    for fund, n in sorted(june_fix.items()):
        log("Price scale corrected", "2026-06", fund, None,
            "Bond/GIC market prices reported per $1 of par (e.g. 1.0021) instead of per $100 as in every other month. Market value was correct.",
            "Market Price multiplied by 100 so prices are comparable across months. Market Value unchanged.", n)

    # ---- source-level issues worth recording ----------------------------------------
    fund_renames = defaultdict(set)
    for f in fact:
        if f["_fund_raw"] and f["_fund_raw"] != f["Fund Short Name"]:
            fund_renames[f["Fund Short Name"]].add(f["_fund_raw"])
    log("Fund name standardised", None, None, None,
        "Jan 2026 uses short fund names (e.g. 'ACPI Strat Growth'); Feb 2026 onward uses long names with stray double spaces / casing (e.g. 'ACPI  Strategic Income Fund', 'Purewealth Income fund').",
        "Mapped every variant to one Fund Short Name (report tab name) with the official Fund Name and Fund Code from the Summary sheet (see DimFund).",
        sum(1 for f in fact if f["_fund_raw"] != f["Fund Short Name"]))

    legacy = {k: v for k, v in risk_src_counter.items() if k in ("Moderate-Low", "Moderate", "Moderate-High", "Medium-high")}
    log("Risk rating standardised", None, None, None,
        "Risk Rating labels changed in Jul 2026 from Moderate-Low/Moderate/Moderate-High to Low-Medium/Medium/Medium-High; one security uses 'Medium-high'. Counts: "
        + ", ".join(f"{k}={v}" for k, v in sorted(legacy.items())),
        "Mapped to the 5-point scale Low / Low-Medium / Medium / Medium-High / High (see DimRiskRating). Original label kept in FactHoldings[Reported Risk Rating Original].",
        sum(legacy.values()))
    log("Risk rating not populated", None, None, None,
        f"Risk Rating is 0 or blank on {risk_src_counter.get('0', 0) + risk_src_counter.get('(blank)', 0)} rows (mostly bonds, and most stocks/ETFs before Jul 2026).",
        "Shown as 'Not Rated' (sort 6).", risk_src_counter.get("0", 0) + risk_src_counter.get("(blank)", 0))
    n_acpi0 = sum(1 for f in fact if f["Reported ACPI Risk Score"] is None)
    log("ACPI risk score not populated", None, None, None,
        "ACPI Risk is 0 for bonds, cash, GICs and (before Jul 2026) most stocks/ETFs/mutual funds - i.e. not scored, not 'zero risk' (Low-rated funds score 10).",
        "0 converted to blank so averages are not dragged down. Use a 'Not Scored' filter where needed.", n_acpi0)
    log("Helper columns dropped", None, None, None,
        "Source sheet contains an empty 'Symbol Start' column (Jan 2026) and an unlabelled fund-list helper column.",
        "Not carried into the dataset.", None)

    # within-month rating conflicts
    by_pm = defaultdict(set)
    for f in fact:
        by_pm[(f["Report Period"], f["Security Key"])].add(f["Reported Risk Rating"])
    for (p, k), v in sorted(by_pm.items()):
        if len(v) > 1:
            log("Conflicting rating within month", p, None, k,
                f"Same security has different risk ratings across funds in the same report: {sorted(v)}.",
                "Kept as reported in FactHoldings; DimSecurity uses the latest report.", None)

    # collisions
    coll = Counter(f["Security Key"] for f in fact if f["Security Key"] != f["Symbol"].upper())
    for k, n in sorted(coll.items()):
        log("Ticker collision split", None, None, k,
            f"Ticker '{k.split(' ')[0]}' is used for two different securities in the source.",
            f"Rows for the second security re-keyed to '{k}'. {REVIEW_NOTES.get(k, '')}", n)

    # June name mismatches
    log("Security name error", "2026-06", None, "XHB / AXC2043 / SAP (SAPUTO) / TCOM (TD) / CASH",
        "Jun 2026 report shows wrong security names for some positions (quantity and price continuous with other months).",
        "FactHoldings keeps the reported name; DimSecurity uses the latest correct name.", None)

    # ---- DimSecurity ------------------------------------------------------------------
    df = pd.DataFrame(fact)
    latest_period = df["Report Period"].max()
    sec_rows = []
    for key, g in df.groupby("Security Key", sort=True):
        g = g.sort_values(["Report Date", "Source File", "Source Row"])
        last_date = g["Report Date"].max()
        lg = g[g["Report Date"] == last_date]

        def mode(col, frame=lg):
            vals = [v for v in frame[col].tolist() if v is not None and not (isinstance(v, float) and pd.isna(v))]
            return Counter(vals).most_common(1)[0][0] if vals else None

        def latest_non_null(col):
            s = g[col].dropna()
            return s.iloc[-1] if len(s) else None

        sym = mode("Symbol")
        rr = mode("Reported Risk Rating")
        names_all = g["Reported Security Name"].dropna().unique().tolist()
        note = REVIEW_NOTES.get(key)
        if note is None and len(set(n.upper() for n in names_all)) > 1:
            note = None  # name variants are normal (abbreviations, '-NL' suffixes); not flagged
        acpi = mode("Reported ACPI Risk Score")
        sec_rows.append({
            "Security Key": key,
            "Symbol": sym,
            "CUSIP": sym[5:] if sym and sym.upper().startswith("CUSIP") else None,
            "Security Name": lg["Reported Security Name"].iloc[-1],
            "Asset Class": mode("Reported Asset Class"),
            "Sector": mode("Reported Sector"),
            "Risk Rating": rr,
            "Risk Rating Sort": RISK_SORT[rr],
            "ACPI Risk Score": None if acpi is None else int(acpi),
            "Liquidity": mode("_liq_label"),
            "Liquidity Days": None if mode("_liq_days") is None else int(mode("_liq_days")),
            "Qualified Investment": latest_non_null("Qualified Investment"),
            "Gated": latest_non_null("Gated"),
            "Classification As Of": last_date,
            "First Report Date": g["Report Date"].min(),
            "Last Report Date": last_date,
            "Reports Held": g["Report Period"].nunique(),
            "Held In Latest Report": "Yes" if (g["Report Period"] == latest_period).any() else "No",
            "Review Flag": "Yes" if note else "No",
            "Review Note": note,
        })
    dim_sec = pd.DataFrame(sec_rows)

    # flagged securities that are not already explained by a ticker-collision entry
    split_keys = set(coll)
    primary_tickers = {k.split(" ")[0] for k in split_keys}
    for rec in dim_sec[dim_sec["Review Flag"] == "Yes"].itertuples(index=False):
        k = rec[0]
        if k in split_keys or k in primary_tickers:
            continue
        note = REVIEW_NOTES[k]
        log("Likely misclassification" if "MISCLASSIFIED" in note else "Flagged for review", None, None, k,
            note, "Kept as reported; DimSecurity[Review Flag] = Yes.", int((df["Security Key"] == k).sum()))

    # classification changes over time (for the log)
    changes = Counter()
    for key, g in df.groupby("Security Key"):
        for col in ("Reported Asset Class", "Reported Sector"):
            if g[col].nunique() > 1:
                seq = g.sort_values("Report Date").drop_duplicates(col)[["Report Period", col]].values.tolist()
                log("Classification changed", None, None, key,
                    f"{col.replace('Reported ', '')} changed over time: " + " -> ".join(f"{v} ({p})" for p, v in seq),
                    "DimSecurity uses the latest value; FactHoldings keeps each month's value.", None)
        rated = g[g["Reported Risk Rating"] != "Not Rated"]
        if rated["Reported Risk Rating"].nunique() > 1:
            changes["risk"] += 1
    log("Risk rating changed", None, None, None,
        f"{changes['risk']} securities have a different (standardised) risk rating in different months, mostly from the Jul 2026 re-rating (e.g. BNS Medium-High -> Medium).",
        "DimSecurity uses the latest report; FactHoldings keeps each month's rating for trend analysis.", changes["risk"])

    # ---- DimFund ----------------------------------------------------------------------
    fund_rows = []
    for short, name, code, variants in FUNDS:
        sub = df[df["Fund Short Name"] == short]
        seen = sorted(set(df.loc[df["Fund Short Name"] == short, "_fund_raw"].dropna()))
        fund_rows.append({
            "Fund Short Name": short,
            "Fund Name": name,
            "Fund Code": code,
            "Source Fund Names": " | ".join(seen) if seen else None,
            "First Report Date": sub["Report Date"].min() if len(sub) else None,
            "Last Report Date": sub["Report Date"].max() if len(sub) else None,
            "Active In Latest Report": "Yes" if (sub["Report Period"] == latest_period).any() else "No",
        })
    for f in unmapped_funds:
        sub = df[df["Fund Short Name"] == f]
        fund_rows.append({"Fund Short Name": f, "Fund Name": f, "Fund Code": None, "Source Fund Names": f,
                          "First Report Date": sub["Report Date"].min(), "Last Report Date": sub["Report Date"].max(),
                          "Active In Latest Report": "Yes" if (sub["Report Period"] == latest_period).any() else "No"})
    dim_fund = pd.DataFrame(fund_rows)

    # ---- DimRiskRating ----------------------------------------------------------------
    dim_risk = pd.DataFrame([{
        "Risk Rating": std,
        "Risk Rating Sort": s,
        "Source Labels": ", ".join(srcs),
        "Typical ACPI Risk Score": typ,
        "Securities (Current)": int((dim_sec["Risk Rating"] == std).sum()),
    } for std, s, srcs, typ in RISK_SCALE])

    dim_period = pd.DataFrame(periods)

    fact_df = df.drop(columns=["_liq_label", "_liq_days", "_fund_raw"])
    fact_df = fact_df.sort_values(["Report Date", "Fund Short Name", "Security Key", "Source Row"]).reset_index(drop=True)

    order = ["Ticker collision split", "Likely misclassification", "Flagged for review", "Missing report",
             "Unmapped fund", "Missing symbol", "Missing symbol backfilled", "Conflicting rating within month",
             "Price scale corrected", "Security name error", "Fund name standardised", "Risk rating standardised",
             "Risk rating not populated", "ACPI risk score not populated", "Classification changed",
             "Risk rating changed", "Missing column", "Blank row removed", "Helper columns dropped"]
    needs_review = {"Ticker collision split", "Likely misclassification", "Flagged for review", "Missing report",
                    "Unmapped fund", "Missing symbol", "Conflicting rating within month"}
    dq_df = pd.DataFrame(dq)
    dq_df["_o"] = dq_df["Category"].map(lambda c: order.index(c) if c in order else len(order))
    dq_df = dq_df.sort_values(["_o", "Report Period", "Security Key"], kind="stable", na_position="first").drop(columns="_o")
    dq_df.insert(1, "Needs Review", dq_df["Category"].map(lambda c: "Yes" if c in needs_review else "No"))
    dq_df.insert(0, "Issue ID", range(1, len(dq_df) + 1))
    dq_df = dq_df.reset_index(drop=True)

    return {
        "DimSecurity": dim_sec,
        "FactHoldings": fact_df,
        "DimFund": dim_fund,
        "DimRiskRating": dim_risk,
        "DimReportPeriod": dim_period,
        "DataQualityLog": dq_df,
    }


# --------------------------------------------------------------------------------------
# Data dictionary
# --------------------------------------------------------------------------------------
DICTIONARY = [
    ("DimSecurity", "Security Key", "Text", "Primary key. Equals the upper-case Symbol, except where one ticker covers two securities (e.g. 'T (AT&T)', 'CASH (BALANCE)'). Unique even case-insensitively."),
    ("DimSecurity", "Symbol", "Text", "Symbol as reported (ticker, fund code or 'CUSIP' + CUSIP)."),
    ("DimSecurity", "CUSIP", "Text", "CUSIP for bonds/GICs whose Symbol starts with 'CUSIP'; blank otherwise."),
    ("DimSecurity", "Security Name", "Text", "Security name from the most recent report (whitespace cleaned)."),
    ("DimSecurity", "Asset Class", "Text", "Asset class from the most recent report (Stock, Bond, ETF, Mutual Fund, Alternative, Liquid Alt, Cash, GIC, Preferred Shares, Derivative, OM)."),
    ("DimSecurity", "Sector", "Text", "Sector from the most recent report."),
    ("DimSecurity", "Risk Rating", "Text", "Standardised risk rating from the most recent report: Low, Low-Medium, Medium, Medium-High, High, Not Rated."),
    ("DimSecurity", "Risk Rating Sort", "Whole number", "1 (Low) .. 5 (High), 6 = Not Rated. Use as 'Sort by column' for Risk Rating."),
    ("DimSecurity", "ACPI Risk Score", "Whole number", "Numeric ACPI risk score (10-90) from the most recent report. Blank = not scored (source value 0)."),
    ("DimSecurity", "Liquidity", "Text", "Liquidity terms as reported (e.g. '1 Day', '90 Days', 'At Maturity', 'Illiquid')."),
    ("DimSecurity", "Liquidity Days", "Whole number", "Liquidity in days where the source gave a number; blank otherwise."),
    ("DimSecurity", "Qualified Investment", "Text", "Yes/No from the most recent report that has the column (not in Jan 2026)."),
    ("DimSecurity", "Gated", "Text", "Yes/No from the most recent report that has the column (not in Jan-Feb 2026)."),
    ("DimSecurity", "Classification As Of", "Date", "Report Date of the report the classification was taken from (latest report holding the security)."),
    ("DimSecurity", "First Report Date", "Date", "First report in which the security is held."),
    ("DimSecurity", "Last Report Date", "Date", "Last report in which the security is held."),
    ("DimSecurity", "Reports Held", "Whole number", "Number of monthly reports in which the security appears."),
    ("DimSecurity", "Held In Latest Report", "Text", "Yes if held in the most recent report."),
    ("DimSecurity", "Review Flag", "Text", "Yes if the classification needs a human check (see Review Note)."),
    ("DimSecurity", "Review Note", "Text", "Why the row is flagged (ticker collision / likely misclassification / name error)."),
    ("FactHoldings", "Report Date", "Date", "Month-end of the report month (from the file name 'MM.YYYY IFM Report.xlsx')."),
    ("FactHoldings", "Report Period", "Text", "Report month as YYYY-MM."),
    ("FactHoldings", "Fund Short Name", "Text", "Foreign key to DimFund."),
    ("FactHoldings", "Security Key", "Text", "Foreign key to DimSecurity."),
    ("FactHoldings", "Symbol", "Text", "Symbol as reported."),
    ("FactHoldings", "Reported Security Name", "Text", "Security name as reported that month (may contain source errors - prefer DimSecurity[Security Name])."),
    ("FactHoldings", "Currency", "Text", "Holding currency (CAD/USD)."),
    ("FactHoldings", "Quantity", "Decimal", "Units / par held."),
    ("FactHoldings", "Market Price", "Decimal", "Market price. Bonds/GICs are per $100 par (Jun 2026 corrected from per $1)."),
    ("FactHoldings", "Market Value CAD", "Decimal", "Market value in CAD as reported."),
    ("FactHoldings", "Weight", "Decimal", "Weight of the holding in the fund (fraction; 0.05 = 5%). Sums to 1 per fund per month."),
    ("FactHoldings", "Reported Asset Class", "Text", "Asset class as reported that month."),
    ("FactHoldings", "Reported Sector", "Text", "Sector as reported that month."),
    ("FactHoldings", "Reported Risk Rating", "Text", "Standardised risk rating as reported that month."),
    ("FactHoldings", "Reported Risk Rating Sort", "Whole number", "Sort key for Reported Risk Rating."),
    ("FactHoldings", "Reported Risk Rating Original", "Text", "Risk rating label exactly as in the source (e.g. 'Moderate-High', '0')."),
    ("FactHoldings", "Reported ACPI Risk Score", "Whole number", "ACPI risk score as reported that month; blank = not scored."),
    ("FactHoldings", "Qualified Investment", "Text", "Yes/No as reported that month (blank in Jan 2026)."),
    ("FactHoldings", "Gated", "Text", "Yes/No as reported that month (blank in Jan-Feb 2026)."),
    ("FactHoldings", "Source File", "Text", "Workbook the row came from."),
    ("FactHoldings", "Source Row", "Whole number", "Row number in that workbook's 'IFM Data' sheet."),
    ("DimFund", "Fund Short Name", "Text", "Primary key. Fund's tab name in the report."),
    ("DimFund", "Fund Name", "Text", "Official fund name from the Summary sheet."),
    ("DimFund", "Fund Code", "Text", "Fund code(s) from the Summary sheet."),
    ("DimFund", "Source Fund Names", "Text", "Every spelling of the fund seen in the IFM Data sheets."),
    ("DimFund", "First Report Date", "Date", "First report with holdings for the fund."),
    ("DimFund", "Last Report Date", "Date", "Last report with holdings for the fund."),
    ("DimFund", "Active In Latest Report", "Text", "Yes if the fund has holdings in the most recent report."),
    ("DimRiskRating", "Risk Rating", "Text", "Standardised risk rating (primary key)."),
    ("DimRiskRating", "Risk Rating Sort", "Whole number", "Sort order (1 = Low ... 5 = High, 6 = Not Rated)."),
    ("DimRiskRating", "Source Labels", "Text", "Source labels mapped to this rating (Jan-Jun 2026 used 'Moderate' wording)."),
    ("DimRiskRating", "Typical ACPI Risk Score", "Whole number", "Most common ACPI score for this rating (individual securities can differ)."),
    ("DimRiskRating", "Securities (Current)", "Whole number", "Number of securities in DimSecurity with this rating."),
    ("DimReportPeriod", "Report Date", "Date", "Month-end of the report month (primary key)."),
    ("DimReportPeriod", "Report Period", "Text", "YYYY-MM."),
    ("DimReportPeriod", "Report Month", "Text", "Display label, e.g. 'Oct 2026' (sort by Report Date)."),
    ("DimReportPeriod", "Source File", "Text", "Workbook processed."),
    ("DimReportPeriod", "IFM Data Sheet Hidden", "Text", "Whether the IFM Data sheet was hidden in that workbook."),
    ("DimReportPeriod", "Holding Rows", "Whole number", "Holding rows loaded from that workbook."),
    ("DataQualityLog", "Issue ID", "Whole number", "Sequential id."),
    ("DataQualityLog", "Needs Review", "Text", "Yes = someone should check / fix this in the source; No = handled automatically or informational."),
    ("DataQualityLog", "Category", "Text", "Type of issue / cleaning step."),
    ("DataQualityLog", "Report Period", "Text", "Month affected (blank = all months)."),
    ("DataQualityLog", "Fund", "Text", "Fund affected, if specific."),
    ("DataQualityLog", "Security Key", "Text", "Security affected, if specific."),
    ("DataQualityLog", "Description", "Text", "What was found in the source."),
    ("DataQualityLog", "Action Taken", "Text", "What the build did about it."),
    ("DataQualityLog", "Rows Affected", "Whole number", "Number of holding rows affected, where countable."),
]


# --------------------------------------------------------------------------------------
# Load
# --------------------------------------------------------------------------------------
NUMBER_FORMATS = {
    "Quantity": "#,##0.####",
    "Market Price": "#,##0.00####",
    "Market Value CAD": "#,##0.00",
    "Weight": "0.00%",
}
WIDTH_CAP = 60


def write_outputs(tables: dict, out: Path, readme_lines: list[str]):
    out.mkdir(parents=True, exist_ok=True)
    csv_dir = out / "csv"
    csv_dir.mkdir(exist_ok=True)
    tables = dict(tables)
    tables["DataDictionary"] = pd.DataFrame(DICTIONARY, columns=["Table", "Column", "Data Type", "Description"])

    for name, frame in tables.items():
        f = frame.copy()
        for c in f.columns:
            if f[c].map(lambda v: isinstance(v, (dt.date, dt.datetime))).any():
                f[c] = f[c].map(lambda v: v.isoformat() if isinstance(v, (dt.date, dt.datetime)) else v)
        # whole-number columns: keep as nullable ints so CSV shows 70 not 70.0
        for c in f.columns:
            if f[c].dtype == float and f[c].dropna().map(float.is_integer).all() and c not in NUMBER_FORMATS:
                f[c] = f[c].astype("Int64")
        f.to_csv(csv_dir / f"{name}.csv", index=False, encoding="utf-8")

    wb = openpyxl.Workbook()
    ws = wb.active
    ws.title = "README"
    ws.column_dimensions["A"].width = 130
    for i, line in enumerate(readme_lines, start=1):
        c = ws.cell(row=i, column=1, value=line)
        c.alignment = Alignment(wrap_text=True, vertical="top")
        if i == 1:
            c.font = Font(bold=True, size=14)
        elif line and line.isupper():
            c.font = Font(bold=True)
            c.fill = PatternFill("solid", fgColor="DDEBF7")

    order = ["DimSecurity", "FactHoldings", "DimFund", "DimRiskRating", "DimReportPeriod", "DataQualityLog", "DataDictionary"]
    for name in order:
        frame = tables[name]
        ws = wb.create_sheet(name)
        cols = list(frame.columns)
        ws.append(cols)
        for rec in frame.itertuples(index=False):
            row = []
            for v in rec:
                if v is None or (isinstance(v, float) and pd.isna(v)) or v is pd.NA:
                    row.append(None)
                elif isinstance(v, pd.Timestamp):
                    row.append(v.date())
                elif hasattr(v, "item") and not isinstance(v, (str, bytes)):
                    row.append(v.item())
                else:
                    row.append(v)
            ws.append(row)
        n_rows = len(frame) + 1
        ref = f"A1:{get_column_letter(len(cols))}{max(n_rows, 2)}"
        t = Table(displayName=name, ref=ref)
        t.tableStyleInfo = TableStyleInfo(name="TableStyleMedium2", showRowStripes=True)
        ws.add_table(t)
        ws.freeze_panes = "A2"
        for j, c in enumerate(cols, start=1):
            letter = get_column_letter(j)
            sample = [str(c)] + [str(v) for v in frame[c].head(500).tolist() if v is not None]
            ws.column_dimensions[letter].width = min(WIDTH_CAP, max(len(s) for s in sample) + 2)
            fmt = NUMBER_FORMATS.get(c)
            is_date = frame[c].map(lambda v: isinstance(v, (dt.date, dt.datetime))).any()
            if fmt or is_date:
                for cell in ws.iter_rows(min_row=2, max_row=n_rows, min_col=j, max_col=j):
                    cell[0].number_format = fmt or "yyyy-mm-dd"
            if c in ("Review Note", "Description", "Action Taken"):
                ws.column_dimensions[letter].width = 90
                for cell in ws.iter_rows(min_row=2, max_row=n_rows, min_col=j, max_col=j):
                    cell[0].alignment = Alignment(wrap_text=True, vertical="top")
    wb.save(out / "IFM_PowerBI_Dataset.xlsx")


def readme(tables) -> list[str]:
    sec, fact, per = tables["DimSecurity"], tables["FactHoldings"], tables["DimReportPeriod"]
    first, last = per["Report Month"].iloc[0], per["Report Month"].iloc[-1]
    return [
        "IFM Security Classification Dataset (Power BI)",
        f"Built {dt.date.today().isoformat()} from the hidden 'IFM Data' sheet of {len(per)} monthly IFM Reports ({first} - {last}).",
        f"{len(sec):,} securities classified; {len(fact):,} holding rows across {fact['Fund Short Name'].nunique()} funds.",
        "",
        "TABLES",
        "DimSecurity - one row per security: Asset Class, Sector, Risk Rating, ACPI Risk Score, Liquidity, Qualified/Gated, review flags. Classification = latest report holding the security.",
        "FactHoldings - every holding row from every month (cleaned) with that month's reported classification, for trend analysis.",
        "DimFund - standardised fund names (Jan 2026 short names and Feb+ long names mapped to one fund).",
        "DimRiskRating - risk scale with sort order; old 'Moderate' labels (Jan-Jun 2026) mapped to the current 'Medium' labels.",
        "DimReportPeriod - one row per monthly report processed.",
        "DataQualityLog - every cleaning step and every source issue found (read this before relying on flagged securities).",
        "DataDictionary - column definitions.",
        "",
        "POWER BI SETUP",
        "1. Get Data > Excel workbook > tick the tables DimSecurity, FactHoldings, DimFund, DimRiskRating, DimReportPeriod (not the sheets).",
        "2. Relationships (Many-to-one, single direction):",
        "     FactHoldings[Security Key]    -> DimSecurity[Security Key]",
        "     FactHoldings[Fund Short Name] -> DimFund[Fund Short Name]",
        "     FactHoldings[Report Date]     -> DimReportPeriod[Report Date]",
        "   DimRiskRating is a reference table: instead of relating it, set DimSecurity[Risk Rating] 'Sort by column' = Risk Rating Sort (same for FactHoldings[Reported Risk Rating]).",
        "3. Set DimReportPeriod[Report Month] 'Sort by column' = Report Date. Format FactHoldings[Weight] as Percentage.",
        "4. Suggested measures:",
        "     Market Value = SUM(FactHoldings[Market Value CAD])",
        "     Weighted ACPI Risk = VAR t = FILTER(FactHoldings, NOT ISBLANK(RELATED(DimSecurity[ACPI Risk Score]))) RETURN DIVIDE(SUMX(t, FactHoldings[Market Value CAD] * RELATED(DimSecurity[ACPI Risk Score])), SUMX(t, FactHoldings[Market Value CAD]))",
        "     Securities = DISTINCTCOUNT(FactHoldings[Security Key])",
        "",
        "KEY CONVENTIONS",
        "Security Key = Symbol in upper case, except where the source uses one ticker for two securities: T (AT&T), ZTS (BMO), SAP (SAPUTO), TCOM (TD), CASH (BALANCE). Always join on Security Key, not Symbol (Power BI treats 'Cash' and 'CASH' as the same value).",
        "ACPI Risk Score blank = not scored (source value 0). Risk Rating 'Not Rated' = source value 0.",
        "DimSecurity uses the latest report's classification; FactHoldings 'Reported ...' columns keep the classification as it was each month.",
        "Securities with Review Flag = Yes have a likely misclassification or ticker collision in the source - see Review Note.",
        "",
        "REBUILD",
        "python3 scripts/build_ifm_dataset.py --src <zip or folder of 'MM.YYYY IFM Report.xlsx'> --out powerbi_dataset",
    ]


def main():
    ap = argparse.ArgumentParser(description=__doc__, formatter_class=argparse.RawDescriptionHelpFormatter)
    root = Path(__file__).resolve().parent.parent
    ap.add_argument("--src", type=Path, default=root / "OneDrive_1_11-30-2026.zip")
    ap.add_argument("--out", type=Path, default=root / "powerbi_dataset")
    a = ap.parse_args()
    tables = build(a.src)
    write_outputs(tables, a.out, readme(tables))
    for k, v in tables.items():
        print(f"{k:16} {len(v):6,} rows")
    print(f"Wrote {a.out / 'IFM_PowerBI_Dataset.xlsx'} and {a.out / 'csv'}/")


if __name__ == "__main__":
    main()
