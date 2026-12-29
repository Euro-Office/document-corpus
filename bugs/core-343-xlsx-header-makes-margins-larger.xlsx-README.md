# Header and footer push the cells down when saved as ODS (XLSX)

Fixed in https://github.com/Euro-Office/core/pull/343

Weekly meter readings on one page, with a header and a footer.

## Steps

1. Convert the file to ODS
2. Open the result in LibreOffice and export it to PDF

- Expected: one page, the header stays 0.3 inch (0.76 cm) below the edge of the paper
- Actual: two pages, weeks 37 to 39 are on the second one. The header and the footer are 1.1 cm further inside the page and the table starts lower. The editor was not checked

## Versions

- Reproduced with 9.3.1-beta.1 (conversion to ODS, result checked in LibreOffice)
- Correct with the development build of 2026-12-27. The fix is on main and not in a 9.3 release. There the page count and the position of the header are right, but the table still starts about 1.1 cm lower than in the XLSX file and the header is indented on both sides

## How the file was made

Written by `scripts/bugs/core-343-xlsx-header-makes-margins-larger.py` (AI-assisted, Python standard library only, same bytes on every run). All names, addresses and data are made up.
