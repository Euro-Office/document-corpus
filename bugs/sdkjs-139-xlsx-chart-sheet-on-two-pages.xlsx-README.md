# Chart sheet is printed on two pages (XLSX)

Reported in https://github.com/Euro-Office/sdkjs/issues/139, fixed in https://github.com/Euro-Office/sdkjs/pull/345

Bicycle counts per month. The chart is on a chart sheet of its own, which is the open sheet. It has the size of a landscape page, and the chart sheet has no page setup, so it is printed on an upright page.

## Steps

1. Convert the file to PDF

- Expected: the whole chart is on one page, scaled down to fit. Excel fills the page with the chart, Euro-Office only makes it smaller
- Actual: two pages. The chart is cut off in August, the rest of the year is on the second page. The editor was not checked

## Versions

- Reproduced with 9.3.1-beta.1 (conversion to PDF)
- Correct with the development build of 2026-12-27. The fix is on main and not in a 9.3 release

## How the file was made

Written by `scripts/bugs/sdkjs-139-xlsx-chart-sheet-on-two-pages.py` (AI-assisted, Python standard library only, same bytes on every run). All names, addresses and data are made up.
