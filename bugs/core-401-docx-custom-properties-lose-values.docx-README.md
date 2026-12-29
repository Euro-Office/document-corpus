# Custom properties of a DOCX lose their value when saved as ODT

Fixed in https://github.com/Euro-Office/core/pull/401

A rental agreement with four custom document properties: a text, a decimal number, a yes/no value and a date. The page itself looks right.

## Steps

1. Convert the file to ODT
2. Look at the user-defined properties in `meta.xml`

- Expected: "Price per hour" is the number 42.5, "Deposit paid" is `true`, "Rental date" is the date 2026-03-14
- Actual: "Price per hour" and "Rental date" are empty, "Deposit paid" is the text "1"

## Versions

- Reproduced with 9.3.1-beta.1 (conversion to ODT)
- Correct with the development build of 2026-12-27. The fix is on main and not in a 9.3 release

## How the file was made

Written by `scripts/bugs/core-401-docx-custom-properties-lose-values.py` (AI-assisted, Python standard library only, same bytes on every run). All names, addresses and data are made up.
