# Picture in the StarView format (SVM) is not shown

Fixed in https://github.com/Euro-Office/core/pull/323

Yearly report of a library. The bar chart is a StarView metafile, a picture format of older office versions.

## Steps

1. Open the file in the editor, or convert it to PDF or DOCX
2. Look at the chart below the first paragraph

- Expected: a chart with four blue bars and their values
- Actual: a black box in the PDF. The DOCX has no picture file

## Versions

- Reproduced with 9.3.1-beta.1 (conversion to PDF and DOCX)
- Correct with the development build of 2026-12-27. The fix is on main and not in a 9.3 release

## How the file was made

Written by `scripts/bugs/core-323-odt-svm-chart-picture-missing.py` (AI-assisted, Python standard library only, same bytes on every run). All names, addresses and data are made up.
