# Thin lines in EMF pictures fade or vanish in the PDF

Reported in https://github.com/Euro-Office/core/issues/718

Lines with a pen width of 0 or 1 in an EMF picture are hard to see in the PDF at normal zoom. The picture is stored in the PDF as a bitmap, so its thin lines get paler when it is scaled down.

## Steps

1. The picture has three black lines with the pen widths 0, 1 and 4
2. Convert the file to PDF and look at it at 100 %

- Expected: Three black lines, the first two thin, as in LibreOffice
- Actual: The first two lines are pale grey, some viewers do not show them at all. They are nearly black only when zoomed in. The third line is black

## Versions

- Seen with 9.3.1-beta.1 and the development build of 2026-12-29 (file conversion, the editor was not checked)
- Not fixed yet

## How the file was made

Written from scratch by a script (AI-assisted), reduced to the bug. All names and data are made up.
