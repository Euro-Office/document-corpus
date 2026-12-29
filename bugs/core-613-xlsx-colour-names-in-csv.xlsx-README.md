# Colours and conditions of number formats end up in the CSV file (XLSX)

Fixed in https://github.com/Euro-Office/core/pull/613

Log of a cold store. The columns use number formats with a colour or a condition: `[Red]0.0`, `[Color10]0.00`, `[>=0]0.00;0.00` and `[Blue]hh:mm`.

## Steps

1. Convert the file to CSV

- Expected: plain values, the first line is `Cell 1,-18.4,3.20,1.60,08:15`
- Actual: the brackets are in the text: `Cell 1,[Red]-18.4,[Color13.20,[>=1.60,[Blue]08:15`. The number 3.20 now reads as 13.20. The editor was not checked

## Versions

- Reproduced with 9.3.1-beta.1 (conversion to CSV)
- Correct with the development build of 2026-12-27. The fix is on main and not in a 9.3 release

## How the file was made

Written by `scripts/bugs/core-613-xlsx-colour-names-in-csv.py` (AI-assisted, Python standard library only, same bytes on every run). All names, addresses and data are made up.
