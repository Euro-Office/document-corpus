# Pivot table on a data cube cannot be saved as XLSB (XLSX)

Fixed in https://github.com/Euro-Office/core/pull/480

Members per country in a pivot table on a data cube. Each country has a property, its capital. The first country points to the first capital, number 0, and leaves the number out because 0 is the default.

## Steps

1. Convert the file to XLSB

- Expected: an XLSB file. After converting it back to XLSX, the four countries point to the capitals 0 to 3
- Actual: the converter crashes and writes no file. With the number 0 written out the same file is converted. The editor was not checked

## Versions

- Reproduced with 9.3.1-beta.1 (conversion to XLSB)
- Correct with the development build of 2026-12-27. The fix is on main and not in a 9.3 release

## How the file was made

Written by `scripts/bugs/core-480-xlsx-pivot-item-properties-crash.py` (AI-assisted, Python standard library only, same bytes on every run). All names, addresses and data are made up.
