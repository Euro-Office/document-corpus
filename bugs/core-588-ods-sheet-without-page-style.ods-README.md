# Sheet without a page style loses header, footer and landscape page (ODS)

Fixed in https://github.com/Euro-Office/core/pull/588

A member list. The sheet does not name a page style, so the page style "Default" applies: A4 landscape, the name of the club in the header, page numbers in the footer.

## Steps

1. Convert the file to XLSX or PDF, or open it in the spreadsheet editor
2. Look at the pages, or at the print preview

- Expected: two landscape pages with the header "Sampletown Water Sports Club" and the footers "Page 1 of 2" and "Page 2 of 2"
- Actual: portrait pages without header and footer. The column "Paid until" does not fit and moves to a page of its own. The editor was not checked

## Versions

- Reproduced with 9.3.1-beta.1 (conversion to XLSX and PDF)
- Correct with the development build of 2026-12-27. The fix is on main and not in a 9.3 release

## How the file was made

Written by `scripts/bugs/core-588-ods-sheet-without-page-style.py` (AI-assisted, Python standard library only, same bytes on every run). All names, addresses and data are made up.
