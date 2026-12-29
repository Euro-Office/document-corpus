# First line of a long equation is centred on its own

Fixed in https://github.com/Euro-Office/sdkjs/pull/382

A note about the water use of a swimming pool. The sum of 28 readings is an equation that needs four lines. Its alignment is "Centred as a group".

## Steps

1. Open the file in the document editor, or convert it to PDF
2. Look at the equation below "Total"

- Expected: all lines start at the same left edge
- Actual: the first line, the word "Total", stands in the centre of the page, the other lines start at the left

## Versions

- Reproduced with 9.3.1-beta.1 (conversion to PDF, the editor was not checked. LibreOffice does not wrap the equation and is no reference here)
- Correct with the development build of 2026-12-27. The fix is on main and not in a 9.3 release

## How the file was made

Written by `scripts/bugs/sdkjs-382-docx-long-equation-first-line-centred.py` (AI-assisted, Python standard library only, same bytes on every run). All names, addresses and data are made up.
