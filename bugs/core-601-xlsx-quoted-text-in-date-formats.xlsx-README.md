# Words in date formats turn into numbers when saving as ODS

Fixed in https://github.com/Euro-Office/core/pull/601

Course dates of a language school. The date formats hold quoted words: "de" in the Spanish dates, "um" and "Uhr" in the German ones, "until" and "Status:" in the English ones.

## Steps

1. Convert the file to ODS
2. Open the ODS file in LibreOffice

- Expected: 2 de March de 2026, 02.03.2026 um 18:30 Uhr, until 16/02/2026 and Status: 15/01/2026. The language of the month name depends on the program
- Actual: letters of the words are read as parts of the date and the quote marks are shown: 2" 2e "March" 2e "2026, 08.05.2026" u5 "18:0" U18r" and 0tatu0: "15/01/2026. "until" is gone. The first three German dates no longer fit into the cell and show ###

## Versions

- Reproduced with 9.3.1-beta.1 (conversion to ODS, result checked in LibreOffice)
- Correct with the development build of 2026-12-27. The fix is on main and not in a 9.3 release

## How the file was made

Written by `scripts/bugs/core-601-xlsx-quoted-text-in-date-formats.py` (AI-assisted, Python standard library only, same bytes on every run). All names, addresses and data are made up.
