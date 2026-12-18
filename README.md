# BSG Excel Exercise

A component-cost analysis workbook. This README describes the corrected file, `BSG_Excel_Exercise_fixed.xlsx`.

## What it does

The workbook takes a dataset of 29 components (manufacturer, country of origin, cost, trade-compliance flag) and answers four questions using formulas only:

1. Total cost of trade-compliant components
2. Total cost by country of origin (COO)
3. Average cost by COO
4. Total cost by manufacturer, plus a Cost + 12% Tax summary

## Sheets

| Sheet | Purpose |
|-------|---------|
| `Exercise` | The task list. `B8` holds the answer to item 1. |
| `Dataset` | Source data (A1:F30). Column `G` adds Cost + Tax 12%. The tax rate is the input cell `J1`. |
| `total cost of the components` | Total cost by COO, in `I:J`. |
| `total cost of component by COO` | Total cost by COO, in `A:B`. |
| `avg cost of component by COO` | Average cost by COO, in `J:K`. |
| `total cost of component by MF` | Total cost by manufacturer, in `H:I`. |
| `pivot cost + tax by COO` | Pivot-style summary of Cost and Cost + 12% Tax by COO, with grand totals. |

## Key formulas

```
Exercise!B8        =SUMIF(Dataset!$F$2:$F$30,"Yes",Dataset!$E$2:$E$30)
Dataset!G2         =E2*(1+$J$1)
COO totals         =SUMIF(Dataset!$D$2:$D$30,$A2,Dataset!$E$2:$E$30)
COO averages       =AVERAGEIF($D$1:$D$30,$J2,$E$1:$E$30)
Manufacturer total =SUMIF($C$1:$C$30,$H2,$E$1:$E$30)
```

## Changes from the original

- Fixed `Exercise!B8`. It was summing the cost for IND instead of the compliant components.
- Filled the empty cost column on the "total cost of component by COO" sheet.
- Added the Cost + Tax 12% column and the `pivot cost + tax by COO` sheet.
- Replaced `UNIQUE()` with plain manufacturer labels on the manufacturer sheet, so the file works outside Excel 365.
- Removed stray spaces from two sheet names.

## Results

| Item | Value |
|------|------:|
| Compliant components total | 439,065.66 |
| All components total | 698,854.27 |
| All components total with 12% tax | 782,716.78 |

## How to use

- Change the tax rate in `Dataset!J1`. Column `G` and the pivot-style sheet update automatically.
- If you add rows to the Dataset, extend the `$2:$30` ranges in the formulas to cover them.
- For a native Excel PivotTable, select `Dataset!A1:G30`, then Insert > PivotTable. Put COO in Rows and Cost and Cost + Tax 12% in Values.

## Assumptions and notes

- "Compliant" is read per component from the `Trade Compliant?` column. MEX has both Yes and NO rows, so this matters for that country.
- `Exercise!B10` averages all rows. The by-COO averages are on the `avg cost of component by COO` sheet.
- The pivot-style sheet uses formulas, not a native PivotTable.

## Verification

Recalculated in LibreOffice: 68 formulas, 0 errors. The compliant total was also checked independently in Python.
