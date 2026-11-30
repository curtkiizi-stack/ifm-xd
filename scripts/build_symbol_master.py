#!/usr/bin/env python3
"""
Build IFM_Symbol_Master.xlsx: one sheet, one row per symbol, four columns
(Symbol, Risk Score, Sector, Asset Class), from the hidden "IFM Data" sheet of
every monthly "MM.YYYY IFM Report.xlsx" workbook.

- Each symbol takes its values from the most recent report that holds it.
- Risk Score = the "ACPI Risk" column. 0 in the source means "not scored" and is left blank.
- Symbols are unique case-insensitively (Power BI treats "Cash" and "CASH" as the same value).

Usage: python3 scripts/build_symbol_master.py [--src zip-or-folder] [--out IFM_Symbol_Master.xlsx]
Requires: openpyxl
"""
import argparse
import io
import re
import zipfile
from collections import Counter
from pathlib import Path

import openpyxl
from openpyxl.worksheet.table import Table, TableStyleInfo

PATTERN = re.compile(r"(\d{2})\.(\d{4}) IFM Report\.xlsx$", re.I)
COLUMNS = {"SYMBOL": "symbol", "ACPI RISK": "score", "SECTOR": "sector", "ASSET CLASS": "asset"}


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

    latest = {}  # SYMBOL (upper) -> (period, [rows in that period])
    for period, blob in sorted(workbooks(a.src)):
        ws = openpyxl.load_workbook(io.BytesIO(blob), data_only=True)["IFM Data"]
        rows = ws.iter_rows(values_only=True)
        hdr = {COLUMNS[clean(h).upper()]: i for i, h in enumerate(next(rows)) if h and clean(h).upper() in COLUMNS}
        for r in rows:
            sym = clean(r[hdr["symbol"]])
            if not sym:
                continue
            key = sym.upper()
            rec = {k: r[i] for k, i in hdr.items()}
            rec["symbol"] = sym
            if key not in latest or latest[key][0] < period:
                latest[key] = (period, [rec])
            elif latest[key][0] == period:
                latest[key][1].append(rec)

    def mode(recs, k):
        vals = [clean(x[k]) if k != "score" else x[k] for x in recs if x[k] is not None]
        return Counter(vals).most_common(1)[0][0] if vals else None

    out = []
    for key in sorted(latest):
        recs = latest[key][1]
        score = mode(recs, "score")
        score = int(score) if isinstance(score, (int, float)) and score != 0 else None
        out.append((key, score, mode(recs, "sector"), mode(recs, "asset")))

    wb = openpyxl.Workbook()
    ws = wb.active
    ws.title = "Symbol Master"
    ws.append(["Symbol", "Risk Score", "Sector", "Asset Class"])
    for row in out:
        ws.append(row)
    ws.add_table(Table(displayName="SymbolMaster", ref=f"A1:D{len(out) + 1}",
                       tableStyleInfo=TableStyleInfo(name="TableStyleMedium2", showRowStripes=True)))
    for col, w in zip("ABCD", (20, 12, 28, 18)):
        ws.column_dimensions[col].width = w
    ws.freeze_panes = "A2"
    wb.save(a.out)
    print(f"{len(out)} symbols -> {a.out}")


if __name__ == "__main__":
    main()
