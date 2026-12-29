# Bullets are 100 times too large after saving as ODP (PPTX)

Fixed in https://github.com/Euro-Office/core/pull/251

Packing list for a hiking weekend, two slides. The bullets have a fixed size of 14 points.

## Steps

1. Convert the file to ODP
2. Open the ODP file in the presentation editor, or convert it to PDF

- Expected: the bullets have 14 points
- Actual: the bullets have 1400 points. In the PDF one green circle covers the title and the text moves to the right. LibreOffice shows normal bullets. Saving from the editor was not checked

## Versions

- Reproduced with 9.3.1-beta.1 (conversion to ODP, then to PDF)
- Correct with the development build of 2026-12-27. The fix is on main and not in a 9.3 release

## How the file was made

Written by `scripts/bugs/core-251-pptx-bullets-hundred-times-too-large.py` (AI-assisted, Python standard library only, same bytes on every run). All names, addresses and data are made up.
