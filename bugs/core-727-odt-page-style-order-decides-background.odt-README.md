# ODT: page 1 gets the background of another page style when that style is stored first

Reported in https://github.com/Euro-Office/core/issues/727

The first page uses the page style "Cover" with a picture as background, the second page uses "Annex", which is grey. When "Annex" is stored before "Cover" in the file, the whole document gets the grey background and the picture is missing. With the two styles stored the other way round, page 1 is right.

## Steps

1. Convert the file to PDF
2. Look at page 1

- Expected: page 1 has the green and yellow picture as background
- Actual: page 1 is grey, the picture is missing

## Versions

- Seen with 9.3.1-beta.1 and the development build of 2026-12-29 (file conversion, the editor was not checked)
- Not fixed yet

## How the file was made

Written from scratch by a script (AI-assisted), reduced to the bug. All names and data are made up.
