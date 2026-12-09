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
data/Car_Sales_Data_Dashboard_FIXED.xlsx     the untouched project workbook, six sheets, 1,097,671 bytes
build/BUILD.md                               how the document is rebuilt, and what each file in build/ is
build/build.py                               the whole document as one Python script: every page, table and figure
build/car.html                               the rendered HTML Chrome prints, an output of build.py
build/figs/                                  the 22 sheet and chart crops the HTML refers to
build/scripts/                               the three throwaway scripts that turned the workbook into those images
```

## The document

Fifty pages in three parts. The analysis: what a dealership needs to know, the 24 fields and what each one means, and what in the 1,000 rows is clean and what is not. The design: how a number gets from a cell to a chart, every sheet and every chart with what it shows and what it cannot, and the reconciliation where the workbook gives two answers to one question. The assurance: the full chart inventory, the formula index, and how to re-check any figure.

It reports the workbook as it is, including the one number the dashboard displays wrongly. The margin reads 67% on the page while the data behind it gives 33.4%, and section 19 of the document shows why and which cell to fix.

## Reproducing the document

`build/` holds the sources: `build.py` writes `car.html`, and Chrome prints that to PDF. The print is not a plain one. The page size and margins come from the `@page` rule inside the script, and the header and footer have to be suppressed, so the Chrome step needs the flags `BUILD.md` lists:

```
python3 build.py
google-chrome --headless=new --no-sandbox --disable-gpu \
  --no-pdf-header-footer \
  --print-to-pdf=car.pdf \
  file:///absolute/path/to/car.html
```

Three paths in `build.py` are the ones the document was built on and need pointing at this repository first: it reads the workbook from `/downloads/Car_Sales_Data_Dashboard_FIXED.xlsx`, it writes `car.html` to `/downloads/build/`, and it refers to its images as `figs/web/` where this repository keeps them in `build/figs/`. `build/car.html` is the printed output as it was produced, so the PDF can be reproduced from it without running the script at all.

## Where the numbers come from

Every figure in the document is either recomputed from the 1,000 rows of the `Car Data` sheet or read from the sheet and cell named beside it. The workbook in `data/` is the source for both, unmodified. Nothing in this repository reruns or refreshes the workbook.

---

Adham Reda · data analyst · Excel, worksheet formulas, PivotTable, Power Query
