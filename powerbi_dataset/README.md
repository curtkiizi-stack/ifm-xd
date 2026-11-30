# IFM Security Classification Dataset (Power BI)

Built from the hidden **`IFM Data`** sheet of every monthly IFM Report in
`OneDrive_1_11-30-2026.zip` (Jan, Feb, Mar, May, Jun, Jul, Aug, Sep, Oct 2026; **April 2026 is not in the zip**).

| File | What it is |
|---|---|
| `IFM_PowerBI_Dataset.xlsx` | One Excel **Table** per sheet. Load this into Power BI. |
| `csv/*.csv` | The same tables as UTF-8 CSV, if you prefer a folder / SharePoint source. |
| `../scripts/build_ifm_dataset.py` | Rebuilds everything from the zip (or a folder of `MM.YYYY IFM Report.xlsx` files). |

## Tables

| Table | Grain | Purpose |
|---|---|---|
| **DimSecurity** | 1 row per security (964) | **The classification:** Asset Class, Sector, Risk Rating, ACPI Risk Score, Liquidity, Qualified Investment, Gated, plus Review Flag / Review Note. Taken from the latest report that holds the security. |
| **FactHoldings** | 1 row per fund × security × month (8,418) | All IFM Data rows, cleaned. Also keeps each month's *reported* classification for trend analysis. |
| DimFund | 1 row per fund (30) | Jan short names and Feb+ long names mapped to one fund, with official name and fund code from the Summary sheet. |
| DimRiskRating | 6 rows | Risk scale and sort order. Jan–Jun "Moderate" labels are mapped to Jul+ "Medium" labels. |
| DimReportPeriod | 1 row per report (9) | Report months loaded, and whether the sheet was hidden. |
| DataQualityLog | 1 row per issue | Every cleaning step and source problem found. `Needs Review = Yes` marks the action items. |
| DataDictionary | 1 row per column | Column definitions. |

## Power BI setup

1. **Get Data → Excel workbook** and tick the *tables* (blue grid icon) `DimSecurity`, `FactHoldings`,
   `DimFund`, `DimRiskRating` and `DimReportPeriod`.
2. Relationships (many-to-one, single direction):
   - `FactHoldings[Security Key]` → `DimSecurity[Security Key]`
   - `FactHoldings[Fund Short Name]` → `DimFund[Fund Short Name]`
   - `FactHoldings[Report Date]` → `DimReportPeriod[Report Date]`
3. Sort by column:
   - `DimSecurity[Risk Rating]` by `Risk Rating Sort`
   - `FactHoldings[Reported Risk Rating]` by `Reported Risk Rating Sort`
   - `DimReportPeriod[Report Month]` by `Report Date`
4. Format `FactHoldings[Weight]` as a percentage.
5. Suggested measures:

```DAX
Market Value = SUM ( FactHoldings[Market Value CAD] )

Weighted ACPI Risk =
VAR t = FILTER ( FactHoldings, NOT ISBLANK ( RELATED ( DimSecurity[ACPI Risk Score] ) ) )
RETURN DIVIDE (
    SUMX ( t, FactHoldings[Market Value CAD] * RELATED ( DimSecurity[ACPI Risk Score] ) ),
    SUMX ( t, FactHoldings[Market Value CAD] )
)

Securities = DISTINCTCOUNT ( FactHoldings[Security Key] )
```

## Conventions you need to know

- **Join on `Security Key`, not `Symbol`.** Some tickers in the source cover two different securities.
  Power BI also treats `Cash` and `CASH` as the same value. Each of these got its own key:
  `T (AT&T)` (vs TELUS `T`), `ZTS (BMO)` (vs Zoetis), `SAP (SAPUTO)` (vs SAP SE ADR),
  `TCOM (TD)` (vs Trip.com) and `CASH (BALANCE)` (vs Global X HISA ETF `CASH`).
- **Risk Rating** uses the five-point scale Low / Low-Medium / Medium / Medium-High / High.
  Source value `0` becomes **Not Rated**.
- **ACPI Risk Score** is the numeric 10–90 score. Source value `0` means *not scored* and is left
  **blank**, so averages aren't pulled down.
- **DimSecurity** uses the classification from the latest report that holds the security
  (`Classification As Of`). The `Reported …` columns in FactHoldings keep each month's values.
  This matters because many securities were re-rated in Jul 2026.
- **June 2026 bond and GIC prices** were reported per $1 of par. They are multiplied by 100 to match
  the other months. Market values were already correct and are unchanged.

## Securities flagged for review (`DimSecurity[Review Flag] = Yes`)

These are likely errors in the source classification lookup. They are kept **as reported** so the
dataset still ties to the IFM report:

| Security Key | Issue |
|---|---|
| `XHB` | iShares Hybrid **Bond** ETF classified Specialty Equity ETF / High / 90. That matches the US SPDR Homebuilders ETF with the same ticker. |
| `ZTS (BMO)` | BMO Short-Term US **Treasury** ETF classified Stock / Healthcare (Zoetis's classification). |
| `TCOM (TD)` | TD Alternative **Commodities** Pool ETF classified Stock / Consumer Discretionary (Trip.com's classification). |
| `SAP (SAPUTO)` | Saputo (dairy) classified Technology (SAP SE's classification). |
| `T (AT&T)` | Inherits TELUS's lookup row. Media / Medium-High is plausible, but please confirm. |
| `BMO71213` | BMO Concentrated Global **Equity** Fund in sector Fixed Income Mutual Fund. |
| `SUN407` | Sun Life **Money Market** fund rated Medium-High. |
| `ARX` | ARC Resources (energy producer) rated Low. |
| `CUSIPG16234109` | Same Brookfield Business Partners units as `BBU.UN`, but a different sector. |
| `AXC2043` | June 2026 shows the wrong security name ("Pulis Real Estate LP 2"). |

## Rebuilding with new months

Put the new `MM.YYYY IFM Report.xlsx` in the zip, or in a folder with the other months, then run:

```bash
pip install openpyxl pandas
python3 scripts/build_ifm_dataset.py --src path/to/zip-or-folder --out powerbi_dataset
```

New fund-name spellings show up in `DataQualityLog` as **Unmapped fund**. Add them to `FUNDS` at the top
of the script. New risk-rating labels stop the build with an explicit error.
