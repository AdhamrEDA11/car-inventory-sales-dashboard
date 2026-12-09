# Car Inventory & Sales - Analysis & Design Document: build sources

This folder rebuilds CIS-AD-01 v1.0 (50 pages, A4) from the HTML source. Nothing here reads the network.

## What is in this folder

- `build.py` - the whole document as one Python script. Every page, table and figure is defined in it; all figures quoted in the text are computed from the workbook's data at the top of the script.
- `car.html` - the rendered HTML that Chrome prints. `build.py` writes it, so it is an output, kept here so the PDF can be reproduced without running anything.
- `figs/` - the 22 cropped sheet and chart images the HTML references. These are the exact images used in the shipped PDF, including the two adjusted after the design review (the colour-doughnut crop and the Feasibility sheet margin).
- `scripts/` - the three throwaway scripts used to turn the workbook into those images, kept for provenance.

`build.py` resolves its paths from its own location, so it reads the workbook at `data/Car_Sales_Data_Dashboard_FIXED.xlsx` and writes `build/car.html`, wherever the repository is checked out.

## Rebuild

```
python3 build/build.py
google-chrome --headless=new --no-sandbox --disable-gpu \
  --no-pdf-header-footer \
  --print-to-pdf=build/car.pdf \
  file://$PWD/build/car.html
```

`build.py` prints the page count when it finishes (50). Page size and margins come from the `@page` rule in the CSS inside the script, not from the Chrome flags. Run the second command from the repository root, because `file://$PWD/...` has to resolve to the `build/car.html` that was just written.

## The source workbook

`data/Car_Sales_Data_Dashboard_FIXED.xlsx` is the untouched project workbook, six sheets: Main, Car Data, Count, Feasibility $, Pivot, Dash_Count. 1,000 rows, 24 fields, 36 charts, 1,788 formulas. The document quotes it by sheet and cell throughout.

## How the figures were made

`scripts/` holds the three throwaway scripts used to turn the workbook into images, kept for provenance:

- `export.py`, `export2.py` - export each sheet area to PDF from a render copy of the workbook.
- `crop.py` - render each PDF to PNG at a fixed width, then crop to the non-white bounding box with an 8px pad.

The render copy had its `_xlfn` dynamic-array formulas stripped, because LibreOffice renders them as `#NAME?`; the cached values are what the crops show. The workbook itself is unmodified.
