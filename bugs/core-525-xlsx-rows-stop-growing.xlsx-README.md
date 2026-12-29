# Automatic row heights become fixed when saving as ODS

Fixed in https://github.com/Euro-Office/core/pull/525

Minutes of a meeting. No row has a height of its own, so each row is as high as its text. The results wrap over two or three lines.

## Steps

1. Convert the file to ODS
2. Open the ODS file in LibreOffice

- Expected: the rows grow with their text, all results can be read
- Actual: every row is one line high, the longer results are cut off. The rows are written with a fixed height

## Versions

- Reproduced with 9.3.1-beta.1 (conversion to ODS, result checked in LibreOffice)
- Correct with the development build of 2026-12-27. The fix is on main and not in a 9.3 release

## How the file was made

Written by `scripts/bugs/core-525-xlsx-rows-stop-growing.py` (AI-assisted, Python standard library only, same bytes on every run). All names, addresses and data are made up.
