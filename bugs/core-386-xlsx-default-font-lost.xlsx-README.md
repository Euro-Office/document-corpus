# Default font is lost when saved as ODS (XLSX)

Fixed in https://github.com/Euro-Office/core/pull/386

An address list in Liberation Serif, 10 pt. The default cell format of the workbook does not name a font, so the first font of the workbook applies.

## Steps

1. Convert the file to ODS
2. Look at the cell style "Normal" in `styles.xml` of the ODS file. It is the style of all empty cells

- Expected: the style has the font Liberation Serif, 10 pt
- Actual: the style has no font at all, so every application uses its own default font for new entries in empty cells. The cells with text keep their font. The editor was not checked

## Versions

- Reproduced with 9.3.1-beta.1 (conversion to ODS, checked in the content of the ODS file)
- Correct with the development build of 2026-12-27. The fix is on main and not in a 9.3 release

## How the file was made

Written by `scripts/bugs/core-386-xlsx-default-font-lost.py` (AI-assisted, Python standard library only, same bytes on every run). All names, addresses and data are made up.
