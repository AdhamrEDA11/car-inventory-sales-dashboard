[![The cover of the Car Inventory & Sales Analysis & Design document](images/00-analysis-and-design.png)](docs/analysis-and-design.pdf)

**[Read the Analysis & Design document (PDF)](docs/analysis-and-design.pdf)** · 50 pages, with the analysis, the design of every sheet and chart, and how each figure was validated

# Car Inventory & Sales

One Excel workbook over 1,000 vehicle records: six sheets, 1,788 worksheet formulas, a PivotTable and 36 charts that answer what is in stock, what has sold, what it earned and what is still sitting on the lot.

## At a glance

| | |
| --- | --- |
| **Vehicles** | 1,000 records, 24 fields, model years 2019 to 2025 |
| **Sold** | 575, a 57.5% sell-through |
| **Revenue on sold units** | $27,365,500 |
| **Realised profit** | $9,127,800, a margin of 33.4% |
| **Still held** | 425 units, $13,881,800 of stock at cost |
| **Workbook** | 6 sheets, 1,788 formulas, 36 charts, one PivotTable, 4 Power Query connections |
| **Built in** | Excel: worksheet formulas, dynamic arrays, a PivotTable and Power Query |

## What is in this repository

```
README.md                                    this file
docs/analysis-and-design.pdf                 the Analysis & Design document, 50 pages
images/00-analysis-and-design.png            the cover of the Analysis & Design document
data/Car_Sales_Data_Dashboard_FIXED.xlsx     the project workbook, six sheets, unmodified
build/BUILD.md                               how the document is rebuilt
build/build.py                               the document as one Python script
build/car.html                               the rendered HTML Chrome prints
build/figs/                                  the 22 sheet and chart crops
build/scripts/                               the three scripts that made those images
```

## The document

Fifty pages in three parts. The analysis: what a dealership needs to know, the 24 fields and what each one means, and what in the 1,000 rows is clean and what is not. The design: how a number gets from a cell to a chart, every sheet and every chart with what it shows and what it cannot, and the reconciliation where the workbook gives two answers to one question. The assurance: the full chart inventory, the formula index, and how to re-check any figure.

It reports the workbook as it is, including the one number the dashboard displays wrongly. The margin reads 67% on the page while the data behind it gives 33.4%, and section 19 of the document shows why and which cell to fix.

## Reproducing the document

`build/` holds the sources. From a fresh clone, at the repository root:

```
python3 build/build.py
google-chrome --headless=new --no-sandbox --disable-gpu \
  --no-pdf-header-footer \
  --print-to-pdf=build/car.pdf \
  file://$PWD/build/car.html
```

`build.py` prints the page count when it finishes (50). The page size and margins come from the `@page` rule inside the script and the header and footer have to be suppressed, so the print needs those flags; a plain print from the browser does not produce this PDF. Both paths resolve from the script's own location, so the workbook is read from `data/` and the HTML is written to `build/`.

Run from a clean checkout of this repository, those two commands produce a 50-page A4 PDF with the same title, CIS-AD-01. The bytes are not identical to `docs/analysis-and-design.pdf`, because Chrome stamps every PDF it writes with its own creation time.

## Where the numbers come from

Every figure in the document is either recomputed from the 1,000 rows of the `Car Data` sheet or read from the sheet and cell named beside it. The workbook in `data/` is the source for both, unmodified. Nothing in this repository reruns or refreshes the workbook.

---

Adham Reda · data analyst · Excel, worksheet formulas, PivotTable, Power Query

---

Code in this repository is [MIT licensed](LICENSE). The written documents and images are © 2026 Adham Reda.
