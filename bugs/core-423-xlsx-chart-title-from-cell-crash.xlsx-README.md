# Chart title linked to a cell crashes the conversion to XLS (XLSX)

Reported in https://github.com/Euro-Office/core/issues/423, fixed in https://github.com/Euro-Office/core/pull/434 and https://github.com/Euro-Office/core/pull/539

The water use of a sports hall with a line chart. The chart title is not typed in, it shows the text of cell A1.

## Steps

1. Convert the file to XLS on the command line: `x2t <file>.xlsx out.xls`. The conversion service itself does not offer XLS

- Expected: an XLS file with the table and the chart, the title is "Water use of the sports hall in 2025". Checked by opening the XLS file in LibreOffice. Some cell colours differ from the original there, that is a different problem
- Actual: the converter crashes and writes no file. With a typed title the same file is converted. The editor was not checked

## Versions

- Reproduced with 9.3.1-beta.1 (conversion to XLS)
- First fixed in 9.3.9, checked with the development build of 2026-12-27

## How the file was made

Written by `scripts/bugs/core-423-xlsx-chart-title-from-cell-crash.py` (AI-assisted, Python standard library only, same bytes on every run). All names, addresses and data are made up.
