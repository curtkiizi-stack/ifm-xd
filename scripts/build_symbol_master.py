#!/usr/bin/env python3
"""
Build the symbol master from Master_Securities_List.xlsx (one row per symbol) and the
hard-coded Power Query scripts that load it into Power BI.

Outputs (next to --out):
  IFM_Symbol_Master.xlsx        sheet "Symbol Master", table SymbolMaster
  SymbolMaster_PowerQuery.txt   the same table as a hard-coded #table (no file needed at refresh)
  MatchSymbol_PowerQuery.txt    M function MatchSymbol(priceSymbol, description) -> master Symbol

Columns: Symbol | Security | Asset Class | Sector | Risk Rating | Risk Score | Liquidity |
         Liquidity Days | Qualified Investment | Gated | Investigate | Investigate Reason

- Values come straight from the master list. Risk Score is its "ACPI Risk" column (blank stays
  blank, 0 stays 0); the name Risk Score is kept so existing Power BI visuals keep working.
- Risk Rating on one scale: Low, Low-Medium, Medium, Medium-High, High; blank or 0 -> "Not Rated".
- Liquidity is text as listed (1, 30, Maturity, Illiquid, ...); Liquidity Days is the number of
  days when the listing is a number, blank otherwise.
- A symbol listed more than once is kept once: the most complete row wins (the lower row on a tie),
  blanks are filled from its other rows, and different values are reported in Investigate Reason.
- Rows with no symbol are left out (they can't be joined on) and printed.
- Symbols are unique case-insensitively (Power BI treats "Cash" and "CASH" as the same value).
- The monthly IFM reports (--reports) are used only to add security-name aliases to MatchSymbol
  and to flag symbols the latest report rates differently from the master list.

Usage: python3 scripts/build_symbol_master.py [--master Master_Securities_List.xlsx]
                                               [--reports OneDrive zip-or-folder] [--out IFM_Symbol_Master.xlsx]
Requires: openpyxl
"""
import argparse
import calendar
import io
import re
import zipfile
from collections import Counter, defaultdict
from pathlib import Path

import openpyxl
from openpyxl.styles import Alignment
from openpyxl.utils import get_column_letter
from openpyxl.worksheet.table import Table, TableStyleInfo

COLS = ["Symbol", "Security", "Asset Class", "Sector", "Risk Rating", "Risk Score", "Liquidity",
        "Liquidity Days", "Qualified Investment", "Gated", "Investigate", "Investigate Reason"]
M_TYPES = {"Risk Score": "Int64.Type", "Liquidity Days": "Int64.Type"}
WIDTHS = {"Symbol": 18, "Security": 48, "Asset Class": 16, "Sector": 24, "Risk Rating": 13, "Risk Score": 11,
          "Liquidity": 11, "Liquidity Days": 14, "Qualified Investment": 20, "Gated": 8, "Investigate": 12,
          "Investigate Reason": 100}

# master-list header (upper, without "?") -> field
MASTER_COLUMNS = {"SECURITY": "Security", "SYMBOL": "Symbol", "ASSET CLASS": "Asset Class",
                  "RISK RATING": "Risk Rating", "LIQUIDITY": "Liquidity", "ACPI RISK": "Risk Score",
                  "SECTOR": "Sector", "QUALIFIED INVESTMENT": "Qualified Investment", "GATED": "Gated"}
# fields compared between duplicate rows of a symbol
VALUE_FIELDS = ["Asset Class", "Sector", "Risk Rating", "Risk Score", "Liquidity", "Qualified Investment", "Gated"]

RATING = {"LOW": "Low", "MODERATE-LOW": "Low-Medium", "LOW-MEDIUM": "Low-Medium", "LOW-MODERATE": "Low-Medium",
          "MODERATE": "Medium", "MEDIUM": "Medium", "MODERATE-HIGH": "Medium-High", "MEDIUM-HIGH": "Medium-High",
          "HIGH": "High"}
SECTOR_FIX = {"ENERY": "Energy"}   # typos in the master list

REPORT_PATTERN = re.compile(r"(\d{2})\.(\d{4}) IFM Report\.xlsx$", re.I)

# Problems found by reviewing the master list against the IFM reports.
KNOWN_ISSUES = {
    "XHB":      "Ticker shared by 2 securities: the master's XHB is SPDR S&P Homebuilders ETF, but the IFM reports also use XHB for iShares DEX Hybrid Bond Index ETF, which gets this Specialty Equity ETF / High classification. Expected Fixed Income ETF for the bond ETF.",
    "ZTS":      "Ticker shared by 2 securities: Zoetis and BMO Short-Term US Treasury ETF (IFM report Oct 2026). The Treasury ETF gets Zoetis's Stock / Healthcare classification.",
    "TCOM":     "Ticker shared by 2 securities: Trip.com ADR and TD Alternative Commodities Pool ETF (IFM reports Jul-Oct 2026). The commodities ETF gets Trip.com's Stock / Consumer Discretionary classification.",
    "SAP":      "Ticker shared by 2 securities: SAP SE ADR and Saputo Inc (IFM reports Mar-Jul 2026). Saputo gets SAP's Technology sector; expected Consumer Staples.",
    "T":        "Ticker shared by 2 securities: TELUS and AT&T (IFM reports Jul-Oct 2026). Both get TELUS's classification; confirm it fits AT&T.",
    "BMO71213": "Likely misclassified: BMO Concentrated Global Equity Fund is in sector Fixed Income Mutual Fund. Expected Equity Mutual Fund.",
    "AXC2043":  "Security name differs: the master list (and the Jun 2026 IFM report) says Pulis Real Estate LP 2 Series F; the other IFM reports say Lankin Real Estate Growth LP Series F. Confirm which security this is.",
    "USD":      "Symbol USD is a currency code, not a security symbol. This is Trez Cap US Opportunity Fund #6, which the IFM reports hold as CUSIP89532K204.",
}


def clean(v):
    return re.sub(r"\s+", " ", str(v)).strip() if v is not None else None


def blank(v):
    return v is None or v == ""


def as_text(v):
    """Cell -> text; whole numbers lose the '.0' Excel gives them."""
    if v is None:
        return None
    if isinstance(v, float) and v.is_integer():
        v = int(v)
    return clean(v) or None


def m_value(v):
    """Python value -> Power Query (M) literal."""
    if v is None:
        return "null"
    if isinstance(v, int):
        return str(v)
    s = str(v).replace('"', '""').replace("#(", "#(#)(")   # escape quotes and M escape sequences
    return f'"{s}"'


def fmt(v):
    return "blank" if blank(v) else str(v)


def read_master(path):
    """-> list of (excel_row, record) for rows with a symbol, list of rows without one, list of fixes."""
    ws = openpyxl.load_workbook(path, data_only=True).worksheets[0]
    rows = ws.iter_rows(values_only=True)
    hdr = {}
    for i, h in enumerate(next(rows)):
        f = MASTER_COLUMNS.get(clean(h).upper().rstrip("?").strip()) if h is not None else None
        if f and f not in hdr:
            hdr[f] = i
    missing = set(MASTER_COLUMNS.values()) - set(hdr)
    if missing:
        raise SystemExit(f"Master list is missing columns: {sorted(missing)}")

    records, no_symbol = [], []
    for n, r in enumerate(rows, start=2):
        raw = {f: r[i] for f, i in hdr.items()}
        if all(blank(v) for v in raw.values()):
            continue
        rec = {"Security": as_text(raw["Security"]), "Symbol": as_text(raw["Symbol"])}
        rec["Asset Class"] = as_text(raw["Asset Class"])
        rating = as_text(raw["Risk Rating"])
        rec["Risk Rating"] = None if rating in (None, "0") else RATING.get(rating.upper(), rating)
        rec["Rating Unknown"] = rating not in (None, "0") and rating.upper() not in RATING
        score = as_text(raw["Risk Score"])
        rec["Risk Score"] = int(score) if score and score.lstrip("-").isdigit() else None
        sector = as_text(raw["Sector"])
        rec["Sector Fix"] = sector if sector and sector.upper() in SECTOR_FIX else None
        rec["Sector"] = SECTOR_FIX.get(sector.upper(), sector) if sector else None
        rec["Liquidity"] = as_text(raw["Liquidity"])
        rec["Qualified Investment"] = as_text(raw["Qualified Investment"])
        rec["Gated"] = as_text(raw["Gated"])
        if rec["Symbol"]:
            records.append((n, rec))
        else:
            no_symbol.append((n, rec))
    return records, no_symbol


def report_workbooks(src: Path):
    if src.is_dir():
        for p in sorted(src.iterdir()):
            if m := REPORT_PATTERN.search(p.name):
                yield (int(m[2]), int(m[1])), p.read_bytes()
    elif src.exists():
        with zipfile.ZipFile(src) as z:
            for n in z.namelist():
                if m := REPORT_PATTERN.search(n):
                    yield (int(m[2]), int(m[1])), z.read(n)


def read_reports(src: Path):
    """-> {NAME: {SYMBOL}}, {SYMBOL: (period, rating, score)} from the latest report holding each symbol."""
    want = {"SYMBOL": "symbol", "SECURITY": "name", "RISK RATING": "rating", "ACPI RISK": "score"}
    names, latest = defaultdict(set), {}
    for period, blob in sorted(report_workbooks(src)):
        ws = openpyxl.load_workbook(io.BytesIO(blob), data_only=True, read_only=True)["IFM Data"]
        rows = ws.iter_rows(values_only=True)
        hdr = {}
        for i, h in enumerate(next(rows)):
            k = want.get(clean(h).upper()) if h is not None else None
            if k and k not in hdr:
                hdr[k] = i
        for r in rows:
            sym = as_text(r[hdr["symbol"]])
            if not sym:
                continue
            sym = sym.upper()
            if name := as_text(r[hdr["name"]]):
                names[name.upper()].add(sym)
            rating = as_text(r[hdr["rating"]])
            rating = None if rating in (None, "0") else RATING.get(rating.upper(), rating)
            score = r[hdr["score"]]
            latest[sym] = (period, rating, int(score) if isinstance(score, (int, float)) and score else None)
    return names, latest


def label(period):
    return f"{calendar.month_abbr[period[1]]} {period[0]}"


def merge(rows):
    """Rows of one symbol -> (merged record, chosen excel row, conflict text or None)."""
    def filled(rec):
        return sum(not blank(rec[f]) for f in VALUE_FIELDS)

    n_chosen, chosen = max(rows, key=lambda nr: (filled(nr[1]), nr[0]))
    out = dict(chosen)
    for f in VALUE_FIELDS:
        if blank(out[f]):
            for _, rec in sorted(rows, key=lambda nr: -nr[0]):
                if not blank(rec[f]):
                    out[f] = rec[f]
                    break
    names = Counter(rec["Security"] for _, rec in rows if rec["Security"])
    if names:
        top = max(names.values())
        out["Security"] = chosen["Security"] if names[chosen["Security"]] == top else names.most_common(1)[0][0]
    out["Sector Fix"] = next((rec["Sector Fix"] for _, rec in rows if rec["Sector Fix"]), None)
    out["Rating Unknown"] = any(rec["Rating Unknown"] for _, rec in rows)

    diffs = []
    for f in VALUE_FIELDS:
        vals = []
        for _, rec in sorted(rows):
            if not blank(rec[f]) and rec[f] not in vals:
                vals.append(rec[f])
        if len(vals) > 1:
            diffs.append(f"{f} {' / '.join(map(str, vals))}")
    conflict = None
    if diffs:
        conflict = (f"Listed {len(rows)} times in the master list (rows {', '.join(str(n) for n, _ in sorted(rows))}) "
                    f"with different values: {'; '.join(diffs)}. Used row {n_chosen}.")
    return out, n_chosen, conflict


def power_query(rows):
    """M script that builds the master as a hard-coded table (no file needed at refresh)."""
    body = ",\n".join("            {" + ", ".join(m_value(r[c]) for c in COLS) + "}" for r in rows)
    col_list = ", ".join(m_value(c) for c in COLS)
    type_list = ", ".join(f'{{{m_value(c)}, {M_TYPES.get(c, "type text")}}}' for c in COLS)
    return (
        "// SymbolMaster: hard-coded symbol master from Master_Securities_List.xlsx (generated by scripts/build_symbol_master.py)\n"
        "// Power BI Desktop: Home > Transform data > select the SymbolMaster query > Advanced Editor,\n"
        "// select everything, paste this script, click Done. (New model: New Source > Blank Query, paste,\n"
        "// then rename the query to SymbolMaster.)\n"
        "let\n"
        "    Source = #table(\n"
        f"        {{{col_list}}},\n"
        "        {\n"
        f"{body}\n"
        "        }\n"
        "    ),\n"
        f"    #\"Changed Type\" = Table.TransformColumnTypes(Source, {{{type_list}}})\n"
        "in\n"
        "    #\"Changed Type\"\n"
    )


def match_function(names, symbols, held):
    """M function MatchSymbol(priceSymbol, description) -> master Symbol (or null).

    Other systems often use a different symbol for the same security (US OTC tickers such as
    ATGFF for AltaGas = ALA, NYSE tickers such as TU for TELUS = T, COP.U vs COP.UN), but the
    security description matches the master/IFM name. So: match on description first, then on
    symbol. Where one name is used by several master symbols (e.g. common and preferred share),
    the price symbol decides if it matches one of them; otherwise the first candidate is used:
    a symbol held in the IFM reports, then a common share, then a non-CUSIP symbol.
    """
    def rank(s):
        return (s not in held, ".PR." in s, s.startswith("CUSIP"), s.isdigit(), len(s), s)

    keys = sorted(names)
    name_keys = ",\n            ".join(m_value(k) for k in keys)
    name_vals = ",\n            ".join("{" + ", ".join(m_value(s) for s in sorted(names[k], key=rank)) + "}" for k in keys)
    sym_list = ", ".join(m_value(s) for s in symbols)
    return (
        "// MatchSymbol: finds the SymbolMaster symbol for a position (generated by scripts/build_symbol_master.py)\n"
        "// Matches on the security description first (works when the price symbol is in another format,\n"
        "// e.g. ATGFF = ALA, NTIOF = NA, TU = T), then on the symbol itself. Returns null if not found.\n"
        "// Power BI Desktop: Transform data > select the MatchSymbol query > Advanced Editor, paste, Done.\n"
        "// (New model: New Source > Blank Query, paste, rename the query to MatchSymbol, then on your\n"
        "// positions query: Add Column > Invoke Custom Function.)\n"
        "let\n"
        "    NameKeys = {\n"
        f"            {name_keys}\n"
        "        },\n"
        "    NameSymbols = {\n"
        f"            {name_vals}\n"
        "        },\n"
        "    NameMap = Record.FromList(NameSymbols, NameKeys),\n"
        f"    Symbols = {{{sym_list}}},\n"
        "    SymbolSet = Record.FromList(List.Repeat({true}, List.Count(Symbols)), Symbols),\n"
        "    Normalize = (t as any) as nullable text =>\n"
        "        if t = null then null\n"
        "        else Text.Upper(Text.Combine(List.Select(Text.SplitAny(Text.From(t), \" #(tab)#(cr)#(lf)#(00A0)\"), each _ <> \"\"), \" \")),\n"
        "    MatchSymbol = (priceSymbol as any, description as any) as nullable text =>\n"
        "        let\n"
        "            sym = if priceSymbol = null then null else Text.Upper(Text.Trim(Text.From(priceSymbol))),\n"
        "            name = Normalize(description),\n"
        "            candidates = if name = null then {} else Record.FieldOrDefault(NameMap, name, {}),\n"
        "            symHit = if sym <> null and sym <> \"\" and Record.HasFields(SymbolSet, sym) then sym else null,\n"
        "            result =\n"
        "                if List.Count(candidates) = 1 then candidates{0}\n"
        "                else if List.Count(candidates) > 1 then (if symHit <> null and List.Contains(candidates, symHit) then symHit else candidates{0})\n"
        "                else symHit\n"
        "        in\n"
        "            result\n"
        "in\n"
        "    MatchSymbol\n"
    )


def main():
    root = Path(__file__).resolve().parent.parent
    ap = argparse.ArgumentParser()
    ap.add_argument("--master", type=Path, default=root / "Master_Securities_List.xlsx")
    ap.add_argument("--reports", type=Path, default=root / "OneDrive_1_11-30-2026.zip")
    ap.add_argument("--out", type=Path, default=root / "IFM_Symbol_Master.xlsx")
    a = ap.parse_args()

    records, no_symbol = read_master(a.master)
    report_names, report_latest = read_reports(a.reports)

    groups = defaultdict(list)                       # SYMBOL (upper) -> [(excel_row, record), ...]
    for n, rec in records:
        groups[rec["Symbol"].upper()].append((n, rec))

    merged = {}
    for key, rows in groups.items():
        rec, n_chosen, conflict = merge(rows)
        rec["Symbol"] = key
        rec["Conflict"] = conflict
        merged[key] = rec

    # Asset classes the master normally scores: at least half their symbols have a non-zero ACPI Risk.
    # Others are not flagged for a missing score (Cash and GIC are always 0; Derivative and Note are
    # never scored; only the eCapital debentures among Bonds have a score).
    per_class = defaultdict(lambda: [0, 0])
    for r in merged.values():
        per_class[r["Asset Class"]][0] += bool(r["Risk Score"])
        per_class[r["Asset Class"]][1] += 1
    scored_classes = {c for c, (scored, n) in per_class.items() if scored * 2 >= n}

    # Same security name under several symbols of the same asset class -> compare their classification.
    by_name = defaultdict(set)
    for _, rec in records:
        if rec["Security"]:
            by_name[rec["Security"].upper()].add(rec["Symbol"].upper())

    def describe(r):
        rating = r["Risk Rating"] or "Not Rated"
        score = "no Risk Score" if r["Risk Score"] is None else f"Risk Score {r['Risk Score']}"
        return f"{r['Sector']} / {rating} / {score}"

    out = []
    for key in sorted(merged):
        o = merged[key]
        reasons = []
        if key in KNOWN_ISSUES:
            reasons.append(KNOWN_ISSUES[key])
        if o["Conflict"]:
            reasons.append(o["Conflict"])
        if o["Sector Fix"]:
            reasons.append(f"Sector '{o['Sector Fix']}' in the master list corrected to {o['Sector']}.")
        if o["Rating Unknown"]:
            reasons.append(f"Risk Rating '{o['Risk Rating']}' is not on the Low..High scale.")

        no_score = not o["Risk Score"]
        no_rating = o["Risk Rating"] is None
        if no_rating and no_score:
            reasons.append("No Risk Rating and no Risk Score in the master list.")
        elif no_rating:
            reasons.append("Has a Risk Score but no Risk Rating in the master list.")
        elif no_score and o["Asset Class"] in scored_classes:
            reasons.append("Has a Risk Rating but no Risk Score in the master list.")

        twins = []
        for other in sorted(by_name.get((o["Security"] or "").upper(), set()) - {key}):
            t = merged[other]
            if t["Asset Class"] == o["Asset Class"] and describe(t) != describe(o):
                twins.append(f"{other} ({describe(t)})")
        if twins:
            reasons.append(f"Same security name as {', '.join(twins)}, classified differently.")

        if key in report_latest:
            period, rating, score = report_latest[key]
            if rating and o["Risk Rating"] and rating != o["Risk Rating"]:
                reasons.append(f"The {label(period)} IFM report rates it {rating}; the master list rates it {o['Risk Rating']} (master value used).")
            if score and o["Risk Score"] and score != o["Risk Score"]:
                reasons.append(f"The {label(period)} IFM report has Risk Score {score}; the master list has {o['Risk Score']} (master value used).")

        liq = o["Liquidity"]
        out.append({
            "Symbol": key,
            "Security": o["Security"],
            "Asset Class": o["Asset Class"],
            "Sector": o["Sector"],
            "Risk Rating": o["Risk Rating"] or "Not Rated",
            "Risk Score": o["Risk Score"],
            "Liquidity": liq,
            "Liquidity Days": int(liq) if liq and liq.isdigit() else None,
            "Qualified Investment": o["Qualified Investment"],
            "Gated": o["Gated"],
            "Investigate": "Yes" if reasons else "No",
            "Investigate Reason": " ".join(reasons) or None,
        })

    # --- Excel
    wb = openpyxl.Workbook()
    ws = wb.active
    ws.title = "Symbol Master"
    ws.append(COLS)
    for o in out:
        ws.append([o[c] for c in COLS])
    last_col = get_column_letter(len(COLS))
    ws.add_table(Table(displayName="SymbolMaster", ref=f"A1:{last_col}{len(out) + 1}",
                       tableStyleInfo=TableStyleInfo(name="TableStyleMedium2", showRowStripes=True)))
    for i, c in enumerate(COLS, start=1):
        ws.column_dimensions[get_column_letter(i)].width = WIDTHS[c]
    reason_col = COLS.index("Investigate Reason") + 1
    for (cell,) in ws.iter_rows(min_row=2, min_col=reason_col, max_col=reason_col):
        cell.alignment = Alignment(wrap_text=True, vertical="top")
    ws.freeze_panes = "B2"
    wb.save(a.out)

    # --- Power Query scripts
    pq_path = a.out.with_name("SymbolMaster_PowerQuery.txt")
    pq_path.write_text(power_query(out), encoding="utf-8")

    symbols = [o["Symbol"] for o in out]
    names = defaultdict(set)
    for name, syms in by_name.items():
        names[name] |= syms
    held = set()
    for name, syms in report_names.items():
        syms = {s for s in syms if s in merged}      # only symbols that exist in the master
        held |= syms
        if syms:
            names[name] |= syms
    fn_path = a.out.with_name("MatchSymbol_PowerQuery.txt")
    fn_path.write_text(match_function(names, symbols, held), encoding="utf-8")

    # --- summary
    n_dup = sum(len(v) > 1 for v in groups.values())
    print(f"{len(records) + len(no_symbol)} master rows -> {len(out)} symbols "
          f"({n_dup} symbols listed more than once, {sum(bool(m['Conflict']) for m in merged.values())} with different values)")
    print(f"{sum(o['Investigate'] == 'Yes' for o in out)} to investigate -> {a.out}")
    for n, rec in no_symbol:
        print(f"Left out (no symbol): row {n} {rec['Security']}")
    missing = sorted(set(report_latest) - set(merged))
    print(f"IFM report symbols not in the master: {len(missing)} {missing[:20]}")
    print(f"Power Query script (hard-coded table) -> {pq_path}")
    print(f"Power Query match function -> {fn_path}")
    print("Asset classes the master scores:", sorted(scored_classes))


if __name__ == "__main__":
    main()
