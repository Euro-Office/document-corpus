# Text without a font size becomes 11 pt instead of 10 pt (ODS)

Fixed in https://github.com/Euro-Office/core/pull/303

A sowing calendar. No style in the file gives a font size. LibreOffice then uses 10 pt.

## Steps

1. Convert the file to PDF or XLSX, or open it in the spreadsheet editor
2. Compare the size of the text with LibreOffice

- Expected: all text is 10 pt
- Actual: the text is about 10 % larger, 11 pt. The XLSX file has no font size, so every application takes its own default. The editor was not checked

## Versions

- Reproduced with 9.3.1-beta.1 (conversion to PDF and to XLSX)
- Correct with the development build of 2026-12-27. The fix is on main and not in a 9.3 release

## How the file was made

Written by `scripts/bugs/core-303-ods-text-larger-without-font-size.py` (AI-assisted, Python standard library only, same bytes on every run). All names, addresses and data are made up.
