# OOXML kitchen-sink test: Spreadsheet Editor

One XLSX that packs in as many OOXML spreadsheet features as fit ("everything but the kitchen sink"), one feature group per
sheet: 45 sheets, about 400 features, 292 function calls, 52 printed pages in LibreOffice. It is the systematic counterpart to
the visual `spreadsheet-editor-features-showcase.xlsx`: formulas come with cached values that were computed independently,
so a reader or a calculation engine can be checked against them.

## Contents

- Overview with links to the sheets and a feature count for each
- Cells: value types, number formats (each with the expected en-US text), dates and times, text formatting, alignment,
  borders and fills, cell styles and theme colours, rows, columns and merges, outline groups and subtotals
- Calculation: formulas and errors, functions of every category except cube, array and dynamic array formulas, what-if data
  tables, defined names, iterative calculation
- Rules and data: conditional formatting (also the 2010 extensions), data validation, tables and structured references,
  filters and sorting, pivot source and two pivot tables
- Charts and drawings: chart types, 3D, stock and surface charts, chart details, a chart sheet, sparklines, shapes, pictures,
  notes and threaded comments, hyperlinks, form controls
- Workbook: protection, print setup, frozen and split panes, page break and page layout views, a right-to-left sheet,
  scenarios, consolidation with its two source sheets, document properties and custom XML, a hidden and a very hidden sheet

Every sheet except the chart sheet starts with a title row and a grey row naming the features it covers.

## How to use it

- Open it in Euro-Office and in Excel side by side and compare sheet by sheet, or export all sheets to PDF and compare the pages
- Read the cached values, recalculate, and compare. `scripts/check-xlsx.py file.xlsx --recalc copy.xlsx` does this for a copy that
  another application recalculated and saved
- Use it for open/save round trips (XLSX -> editor -> XLSX, XLSX -> ODS)
- It is not meant for performance tests: each sheet holds only a little data

Protected sheet and workbook structure have no password.

## How it was made

Written by an AI-assisted Python script (`scripts/generate-xlsx.py`, standard library only) from ECMA-376 and the Microsoft Open
Specifications. No office application or file library was involved, no template was used. The script computes the cached values
itself and writes the same bytes on every run. All data and pictures are generated; names and addresses at example.org are
made up.

Checked with `scripts/check-xlsx.py`: package structure, unique ids, and the ECMA-376 transitional schemas after removing extension
markup. Converted and recalculated with LibreOffice 26.8.3.1.

## Known limits

- It opens in Excel without a repair prompt (2026-12-29). The sheets have not been compared one by one
- Threaded comments, persons, VML and the content of extension lists (2010 conditional formats, sparklines) have no schema in
  ECMA-376 or are skipped by it, so only their XML syntax and relationships are checked
- Left out: slicers and timelines, SmartArt, the newer chart types (waterfall, funnel, map), ActiveX, embedded objects,
  external links, data connections, cube functions, custom views, ISO date cells, macros
- Form controls are stored as VML only, as Excel 2007 wrote them, and the button has no action
- Conditional format "last 7 days" and the volatile functions depend on the day the file is opened. Their results are chosen
  to stay the same
- LibreOffice differs from the cached values in 15 cells outside the pivot tables: `LAMBDA`, a spill reference, rounding in
  `PERCENTRANK.INC`, booleans in text and type functions, three error codes, two structured references, and a few stored
  values. It also counts serial numbers 0 to 60 one day earlier than Excel, by design
- LibreOffice does not draw surface charts, pattern and gradient cell fills, line sparklines, bullets in shapes, or the header
  picture, and it reads the input ranges of the form controls from the first sheet
