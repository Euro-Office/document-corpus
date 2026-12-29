# Numbers, dates and yes/no values in custom properties of an ODT become text

Fixed in https://github.com/Euro-Office/core/pull/401

An inspection record of a playground with five custom document properties: a text, two numbers, a yes/no value and a date. The page itself looks right.

## Steps

1. Convert the file to DOCX
2. Look at `docProps/custom.xml`, or at the custom properties in the file information

- Expected: "Equipment count" and "Fall height in metres" are numbers, "Released" is a yes/no value, "Next inspection" is a date
- Actual: all five properties are text

## Versions

- Reproduced with 9.3.1-beta.1 (conversion to DOCX)
- Correct with the development build of 2026-12-27. The fix is on main and not in a 9.3 release

## How the file was made

Written by `scripts/bugs/core-401-odt-custom-properties-become-text.py` (AI-assisted, Python standard library only, same bytes on every run). All names, addresses and data are made up.
