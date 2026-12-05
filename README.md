# Online Retail sales reconciliation (Excel + Power Query + SQL)

A finance-grade reconciliation of the [UCI Online Retail dataset](https://archive.ics.uci.edu/dataset/352/online-retail)
(UK online retailer, 541,909 invoice lines, 1 Dec 2010 to 9 Dec 2011, GBP).

**The problem:** a sales sheet that only sums positive invoices overstates performance. Finance needs a monthly net
sales figure that reconciles to source, and merchandising needs to know which products look different once credits
are taken into account.

[Download the Excel dashboard](https://github.com/akanksha-ghadage/online-retail-sales-reconciliation/raw/main/excel/Retail_Sales_Reconciliation.xlsx) · [Read the finance handoff](reports/finance_handoff.md)

The published workbook was finalized in Microsoft Excel for Windows with Power Query, native PivotTables, PivotCharts, and month and country slicers. Open the **Dashboard** tab for the executive view. The Windows setup script is available for rebuilding those objects after regenerating the workbook.

![Static overview of the workbook showing gross sales, credits, net sales, and monthly charts](reports/dashboard-overview.png)

## Results

| Measure (full period) | GBP |
| --- | --- |
| Gross sales (valid positive sale lines) | 10,247,219.32 |
| Credits and negative adjustments | 475,901.16 |
| Net sales | 9,771,318.16 |
| Credit value ratio (credits / gross) | 4.6% (3.1% for complete months only) |

- Every one of the 541,909 source lines is accounted for: 531,208 included, 10,701 excluded, each with a reason.
- Excel and an independent SQL implementation agree to the penny in all 13 months and for the full period.
- The product lookup has exactly one row per product key (3,958) and adds zero rows to the transactions.
- 61 product and country combinations change rank materially after credits ([list](reports/Product_Exception_List.csv)).
- Finance handoff: [investigate 47566B Tea Time Party Bunting](reports/finance_handoff.md). A £3,315 credit appears to
  be booked to the wrong stock code.

## Repository layout

| Path | What it is |
| --- | --- |
| `excel/Retail_Sales_Reconciliation.xlsx` | The workbook: Dashboard, Monthly Pivot, Product Review, Checks, Exceptions, Reconciliation, Recon Sample, ProductLookup, Lines (every source row), SQL output, Notes, Power Query M |
| `excel/finish_in_excel.ps1` | Rebuilds the Power Query queries, native PivotTables, PivotCharts, and slicers in Excel for Windows |
| `powerquery/*.pq` | Power Query M: source parameter, `qryLines`, `qryProductLookup`, `qryProductSummary` |
| `sql/01-06_*.sql` | SQL report (SQLite): classification, audit, month x country with `LAG`, product ranks with `ROW_NUMBER`, exceptions |
| `sql/output/*.csv` | SQL results |
| `python/` | Scripts that prepare the data, apply the rules and build the workbook |
| `reports/` | Reconciliation report, product exception list, finance handoff |

## Rules

**Money:** line amount = quantity x unit price. Gross = included lines with positive quantity on non-`C` invoices.
Credits = absolute value of included negative lines, split into `C`-prefixed cancellations and negative non-`C` lines.
Net = gross minus credits. The credit value ratio is a value ratio, not a return rate, because credits are not linked
to their original sale.

**Exclusions**, applied in order (the first matching reason wins):

| Code | Reason | Lines |
| --- | --- | --- |
| E1 | Invalid field (missing key, zero qty, date out of range) | 0 |
| E2 | Bad-debt adjustment (`A` invoices) | 3 |
| E3 | Non-merchandise code: POST, DOT, M, C2, D, S, BANK CHARGES, AMAZONFEE, CRUK, gift vouchers | 2,943 |
| E4 | Zero price with negative quantity (stock write-offs; this covers all 1,336 negative non-`C` lines) | 1,336 |
| E5 | Zero price with positive quantity (includes every blank-description line) | 1,162 |
| E6 | Negative unit price | 0 |
| E7 | Exact repeat of an earlier line (all 8 source fields identical; first kept) | 5,257 |

A missing CustomerID never excludes a line on its own (131,549 included lines have none). Invoice numbers, stock codes
and customer IDs are kept as text. `ProductKey = UPPER(TRIM(StockCode))`. December 2011 covers 1 to 9 Dec only. It is
flagged as partial and left out of month-over-month comparisons.

## Reproduce

Download `Online Retail.xlsx` from UCI into `data/`, then:

```bash
python python/prepare.py "data/Online Retail.xlsx" work     # source -> work/raw.pkl, work/source_lines.csv
python python/clean.py work                                  # rules + product lookup
python sql/run_sql.py work                                   # independent SQL report -> sql/output/
python python/build_wb.py work excel/Retail_Sales_Reconciliation.xlsx
```

After regenerating the workbook, open it in Excel to recalculate formulas. To rebuild the native PivotTables, PivotCharts, slicers, and Power Query connection, run this in Windows with Microsoft Excel installed:

```powershell
powershell -ExecutionPolicy Bypass -File excel\finish_in_excel.ps1 -Workbook excel\Retail_Sales_Reconciliation.xlsx -Source "data\Online Retail.xlsx"
```

## Tracing a figure

On the Dashboard, pick a month and a country. On the Lines sheet, filter `InvoiceMonth`, `Country` and
`Status = Included`. The sum of `GrossAmt` equals the gross tile and the sum of `CreditAmt` equals the credits tile.
`SourceRow` is the row number in both the Lines sheet and the original file.

Data: Chen, D. (2015). Online Retail. UCI Machine Learning Repository. CC BY 4.0.
