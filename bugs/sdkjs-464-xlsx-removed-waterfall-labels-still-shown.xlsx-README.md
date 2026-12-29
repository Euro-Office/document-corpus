# Removed labels of a waterfall chart are still shown (XLSX)

Fixed in https://github.com/Euro-Office/sdkjs/pull/464

The cash of a school shop over a year, with a waterfall chart. The amounts stand as data labels at the bars.

## Steps

1. Remove the data labels of the chart with a macro or a Document Builder script: `Api.GetActiveSheet().GetAllCharts()[0].SetShowDataLabels(false, false, false, false)`
2. Save the file as PDF or XLSX

- Expected: the bars have no labels any more
- Actual: all labels are still there in the PDF, and the chart in the XLSX file still has them switched on. Removing them by hand in the editor was not checked

## Versions

- Reproduced with 9.3.1-beta.1 and the development build of 2026-12-27 (Document Builder script)
- The fix was merged to main on 2026-12-28 and is not in a 9.3 release. Not checked with the fix

## How the file was made

Written by `scripts/bugs/sdkjs-464-xlsx-removed-waterfall-labels-still-shown.py` (AI-assisted, Python standard library only, same bytes on every run). All names, addresses and data are made up.
