# Default tab distance of an ODT is written to DOCX with decimals

Fixed in https://github.com/Euro-Office/core/pull/249

A rehearsal plan whose columns are set with tab characters. The document uses the default tab distance of 1.251 cm, as LibreOffice does. The page looks the same with and without the bug.

## Steps

1. Convert the file to DOCX
2. Look at `w:defaultTabStop` in `word/settings.xml`

- Expected: `w:val="709"`, a whole number
- Actual: `w:val="709.184"`. Decimals are not allowed there, so the file does not follow the schema

## Versions

- Reproduced with 9.3.1-beta.1 (conversion to DOCX)
- Correct with the development build of 2026-12-27. The fix is on main and not in a 9.3 release

## How the file was made

Written by `scripts/bugs/core-249-odt-default-tab-distance-decimals.py` (AI-assisted, Python standard library only, same bytes on every run). All names, addresses and data are made up.
