# ODT: a picture anchored "as character" without a graphic style moves to the top of the page

Reported in https://github.com/Euro-Office/core/issues/725

A picture that stands in the text line (`text:anchor-type="as-char"`) floats to the top left of the page when its frame names no graphic style. The same picture with a graphic style stays in its line.

## Steps

1. Convert the file to PDF
2. Look for the picture after "Picture here:"

- Expected: the picture stands in the line, between "Picture here:" and "after it."
- Actual: the picture is at the top left of the page and the first lines wrap around it

## Versions

- Seen with 9.3.1-beta.1 and the development build of 2026-12-29 (file conversion, the editor was not checked)
- Not fixed yet

## How the file was made

Written from scratch by a script (AI-assisted), reduced to the bug. All names and data are made up.
