# Page margins are too small when the page style gives none (ODS)

Fixed in https://github.com/Euro-Office/core/pull/302

The attendance list of a choir, two pages long, with a page header and footer. The page style does not give any margins. LibreOffice then uses 2 cm on each side and puts the header and footer between that margin and the table.

## Steps

1. Convert the file to PDF or XLSX, or open it in the spreadsheet editor
2. Look at the margins and at the page break

- Expected: 2 cm margins, the table starts below the space of the header. In the PDF file the first page ends at "Grace C."
- Actual: the XLSX file has no page margins, so the narrower defaults of the application are used. Header and table start too high, and the first page holds three more rows, up to "Judy C.". The editor was not checked

## Versions

- Reproduced with 9.3.1-beta.1 (conversion to PDF and to XLSX)
- Correct with the development build of 2026-12-27. The fix is on main and not in a 9.3 release

## How the file was made

Written by `scripts/bugs/core-302-ods-default-page-margins-lost.py` (AI-assisted, Python standard library only, same bytes on every run). All names, addresses and data are made up.
