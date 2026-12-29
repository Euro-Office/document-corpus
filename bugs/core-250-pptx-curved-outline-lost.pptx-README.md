# Shape with curves is drawn wrong after saving as ODP (PPTX)

Fixed in https://github.com/Euro-Office/core/pull/250

Route profile of a hike, one slide. The hills are a freeform shape made of quadratic curves.

## Steps

1. Convert the file to ODP
2. Open the ODP file in LibreOffice

- Expected: two rounded hills from the start to the end of the route
- Actual: a small spiky shape at the left edge, the outline and the rest of the hills are missing. Saving from the editor was not checked

## Versions

- Reproduced with 9.3.1-beta.1 (conversion to ODP)
- Correct with the development build of 2026-12-27. The fix is on main and not in a 9.3 release

## How the file was made

Written by `scripts/bugs/core-250-pptx-curved-outline-lost.py` (AI-assisted, Python standard library only, same bytes on every run). All names, addresses and data are made up.
