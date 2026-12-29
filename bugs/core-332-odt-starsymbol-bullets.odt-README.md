# Bullets in the font StarSymbol are not shown

Fixed in https://github.com/Euro-Office/core/pull/332 and https://github.com/Euro-Office/sdkjs/pull/188

A packing list with arrows, ticks and dots as bullets. They ask for the font StarSymbol, as old office versions wrote it.

## Steps

1. Open the file in the editor, or convert it to PDF
2. Look at the bullets of the three lists

- Expected: an arrow, a tick or a dot in front of every item
- Actual: no bullet at all, only the empty space

## Versions

- Reproduced with 9.3.1-beta.1 (conversion to PDF)
- Correct with the development build of 2026-12-27. The fix is on main and not in a 9.3 release

## How the file was made

Written by `scripts/bugs/core-332-odt-starsymbol-bullets.py` (AI-assisted, Python standard library only, same bytes on every run). All names, addresses and data are made up.
