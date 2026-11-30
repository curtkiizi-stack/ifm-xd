#!/usr/bin/env python3
"""
Build IFM_Symbol_Master.xlsx: one sheet, one row per symbol, from the hidden
"IFM Data" sheet of every monthly "MM.YYYY IFM Report.xlsx" workbook.

Columns: Symbol | Risk Score | Risk Rating | Sector | Asset Class | Investigate | Investigate Reason

- Each symbol takes its values from the most recent report that holds it (no averaging). Older
  reports are only used for symbols that are not in a newer one, so a security a fund bought
  in an earlier month can still be classified.
- Risk Score  = "ACPI Risk" exactly as reported (0 = not scored in the source).
- Risk Rating = "Risk Rating" on one scale: Low, Low-Medium, Medium, Medium-High, High
                (Jan-Jun 2026 "Moderate" labels mapped to "Medium"); 0 in the source -> "Not Rated".
- Investigate = Yes when the classification looks wrong or incomplete (KNOWN_ISSUES and the
  rules in main()).
- Symbols are unique case-insensitively (Power BI treats "Cash" and "CASH" as the same value).

Usage: python3 scripts/build_symbol_master.py [--src zip-or-folder] [--out IFM_Symbol_Master.xlsx]
Requires: openpyxl
"""
import argparse
import calendar
import io
import re
import zipfile
from collections import defaultdict
from pathlib import Path

import openpyxl
from openpyxl.styles import Alignment
from openpyxl.worksheet.table import Table, TableStyleInfo

PATTERN = re.compile(r"(\d{2})\.(\d{4}) IFM Report\.xlsx$", re.I)
COLUMNS = {"SYMBOL": "symbol", "SECURITY": "name", "ACPI RISK": "score", "RISK RATING": "rating",
           "SECTOR": "sector", "ASSET CLASS": "asset"}
RATING = {"LOW": "Low", "MODERATE-LOW": "Low-Medium", "LOW-MEDIUM": "Low-Medium", "MODERATE": "Medium",
          "MEDIUM": "Medium", "MODERATE-HIGH": "Medium-High", "MEDIUM-HIGH": "Medium-High", "HIGH": "High"}

# Problems found by reviewing the source data. Checked at symbol level.
KNOWN_ISSUES = {
    "XHB":      "Likely misclassified: iShares Hybrid Bond ETF is classed Specialty Equity ETF / High (matches the US homebuilders ETF with the same ticker). Expected Fixed Income ETF.",
    "ZTS":      "Ticker used for 2 securities: Zoetis and BMO Short-Term US Treasury ETF (Gilpin, Oct 2026). The Treasury ETF gets Zoetis's Stock / Healthcare classification.",
    "TCOM":     "Ticker used for 2 securities: Trip.com ADR and TD Alternative Commodities Pool ETF (Innova TAA). The commodities ETF gets Trip.com's Stock / Consumer Discretionary classification.",
    "SAP":      "Ticker used for 2 securities: SAP SE ADR and Saputo Inc (IFCPW, to Aug 2026). Saputo gets SAP's Technology sector; expected Consumer Staples.",
    "T":        "Ticker used for 2 securities: TELUS and AT&T (GWPEF). Both get one classification; confirm it fits both.",
    "BMO71213": "Likely misclassified: BMO Concentrated Global Equity Fund is in sector Fixed Income Mutual Fund. Expected Equity Mutual Fund.",
    "SUN407":   "Likely misclassified: Sun Life Money Market Fund is rated Medium-High. Expected Low.",
    "ARX":      "Possible rating error: ARC Resources (energy producer) is rated Low.",
    "CUSIPG16234109": "Same security as BBU.UN (Brookfield Business Partners units) but sector differs: Financials here, Industrials on BBU.UN.",
    "AXC2043":  "Security name differs between reports (Lankin Real Estate Growth LP; Jun 2026 shows Pulis Real Estate LP 2). Confirm which security this is.",
}


def workbooks(src: Path):
    if src.is_dir():
        for p in sorted(src.iterdir()):
            if m := PATTERN.search(p.name):
                yield (int(m[2]), int(m[1])), p.read_bytes()
    else:
        with zipfile.ZipFile(src) as z:
            for n in z.namelist():
                if m := PATTERN.search(n):
                    yield (int(m[2]), int(m[1])), z.read(n)


def clean(v):
    return re.sub(r"\s+", " ", str(v)).strip() if v is not None else None


def main():
    root = Path(__file__).resolve().parent.parent
    ap = argparse.ArgumentParser()
    ap.add_argument("--src", type=Path, default=root / "OneDrive_1_11-30-2026.zip")
    ap.add_argument("--out", type=Path, default=root / "IFM_Symbol_Master.xlsx")
    a = ap.parse_args()

    history = defaultdict(list)  # SYMBOL (upper) -> [(period, record), ...] in report order
    for period, blob in sorted(workbooks(a.src)):
        ws = openpyxl.load_workbook(io.BytesIO(blob), data_only=True)["IFM Data"]
        rows = ws.iter_rows(values_only=True)
        hdr = {}
        for i, h in enumerate(next(rows)):
            k = COLUMNS.get(clean(h).upper()) if h else None
            if k and k not in hdr:
                hdr[k] = i
        for r in rows:
            sym = clean(r[hdr["symbol"]])
            if not sym:
                continue
            rec = {k: r[i] for k, i in hdr.items()}
            history[sym.upper()].append((period, {
                "Risk Score": int(rec["score"]) if isinstance(rec["score"], (int, float)) else 0,
                "Risk Rating": RATING.get(clean(rec["rating"]).upper(), "Not Rated") if rec["rating"] is not None else "Not Rated",
                "Sector": clean(rec["sector"]),
                "Asset Class": clean(rec["asset"]),
            }))

    def label(period):
        return f"{calendar.month_abbr[period[1]]} {period[0]}"

    # Asset classes the source scores at all. Bond, Cash, GIC and Derivative never get an ACPI score,
    # so a 0 score is only a gap for the other classes.
    scored_classes = {rec["Asset Class"] for h in history.values() for _, rec in h if rec["Risk Score"]}

    out = []
    for key in sorted(history):
        h = history[key]
        last = max(p for p, _ in h)
        latest_recs = [rec for p, rec in h if p == last]
        o = {"Symbol": key, **latest_recs[0]}          # values from the most recent report holding the symbol
        when = label(last)

        reasons = []
        if key in KNOWN_ISSUES:
            reasons.append(KNOWN_ISSUES[key])
        if any(rec != latest_recs[0] for rec in latest_recs):
            reasons.append(f"Funds report different classifications for this symbol in {when}.")
        no_score, no_rating = o["Risk Score"] == 0, o["Risk Rating"] == "Not Rated"
        if no_score and no_rating:
            reasons.append(f"No Risk Rating and no Risk Score in its most recent report ({when}).")
        elif no_rating:
            reasons.append(f"Has a Risk Score but no Risk Rating in its most recent report ({when}).")
        elif no_score and o["Asset Class"] in scored_classes:
            reasons.append(f"Has a Risk Rating but no Risk Score in its most recent report ({when}).")
        if no_rating:
            prev = [(p, rec["Risk Rating"]) for p, rec in h if rec["Risk Rating"] != "Not Rated"]
            if prev:
                reasons.append(f"Was rated {prev[-1][1]} in {label(prev[-1][0])}.")
        if no_score:
            prev = [(p, rec["Risk Score"]) for p, rec in h if rec["Risk Score"]]
            if prev:
                reasons.append(f"Had Risk Score {prev[-1][1]} in {label(prev[-1][0])}.")
        o["Investigate"] = "Yes" if reasons else "No"
        o["Investigate Reason"] = " ".join(reasons) or None
        out.append(o)

    cols = ["Symbol", "Risk Score", "Risk Rating", "Sector", "Asset Class", "Investigate", "Investigate Reason"]
    wb = openpyxl.Workbook()
    ws = wb.active
    ws.title = "Symbol Master"
    ws.append(cols)
    for o in out:
        ws.append([o[c] for c in cols])
    ws.add_table(Table(displayName="SymbolMaster", ref=f"A1:G{len(out) + 1}",
                       tableStyleInfo=TableStyleInfo(name="TableStyleMedium2", showRowStripes=True)))
    for col, w in zip("ABCDEFG", (20, 12, 14, 26, 17, 13, 100)):
        ws.column_dimensions[col].width = w
    for (cell,) in ws.iter_rows(min_row=2, min_col=7, max_col=7):
        cell.alignment = Alignment(wrap_text=True, vertical="top")
    ws.freeze_panes = "A2"
    wb.save(a.out)

    n_inv = sum(o["Investigate"] == "Yes" for o in out)
    print(f"{len(out)} symbols, {n_inv} to investigate -> {a.out}")
    print("Asset classes the source scores:", sorted(scored_classes))


if __name__ == "__main__":
    main()
