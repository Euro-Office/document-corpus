# DOCX: a table row with a wrapped shape does not move to the next page and is cut off

Reported in https://github.com/Euro-Office/sdkjs/issues/475

A table row near the end of a page holds a shape with square text wrapping that is higher than the space left. The row stays on the page, runs through the bottom margin and is cut off at the edge of the paper. The same shape in a normal paragraph moves to the next page.

## Steps

1. Convert the file to PDF
2. Look at the end of page 1

- Expected: the row with the blue box starts on page 2
- Actual: the row starts on page 1 and the lower part of the box and the row is cut off

## Versions

- Seen with 9.3.1-beta.1 and the development build of 2026-12-29 (file conversion, the editor was not checked)
- Not fixed yet

## How the file was made

Written from scratch by a script (AI-assisted), reduced to the bug. All names and data are made up.
