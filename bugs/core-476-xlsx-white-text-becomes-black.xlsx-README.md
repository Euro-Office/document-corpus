# White text turns black and black cells lose their fill when saving as ODS

Fixed in https://github.com/Euro-Office/core/pull/476

Opening hours of a pool. The white text, the white lines and the black cells for "closed" are stored as system colours (index 64 and 65), as some programs write black and white.

## Steps

1. Convert the file to ODS
2. Open the ODS file in LibreOffice

- Expected: white text on dark blue and black cells, white lines
- Actual: the table head and the days are black on dark blue and hardly readable, the lines are black. The cells for "closed" have no black fill

## Versions

- Reproduced with 9.3.1-beta.1 (conversion to ODS, result checked in LibreOffice)
- Correct with the development build of 2026-12-27. The fix is on main and not in a 9.3 release

## How the file was made

Written by `scripts/bugs/core-476-xlsx-white-text-becomes-black.py` (AI-assisted, Python standard library only, same bytes on every run). All names, addresses and data are made up.
