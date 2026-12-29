# Rows with wrapped text are missing in the PDF (XLSX)

Fixed in https://github.com/Euro-Office/sdkjs/pull/238

An inspection list with 80 numbered rows and long wrapped remarks. The rows have no stored height, it follows from the text.

## Steps

1. Convert the file to PDF
2. Look for the numbers 1 to 80 in the first column

- Expected: all 80 rows and the line "Inspected by Alice Example" are printed, on five pages
- Actual: the rows 70 to 80 and the last line are missing, on no page at all. The PDF has four pages. The editor was not checked

## Versions

- Reproduced with 9.3.1-beta.1 (conversion to PDF)
- Correct with the development build of 2026-12-27. The fix is on main and not in a 9.3 release

## How the file was made

Written by `scripts/bugs/sdkjs-238-xlsx-wrapped-rows-missing-in-pdf.py` (AI-assisted, Python standard library only, same bytes on every run). All names, addresses and data are made up.
