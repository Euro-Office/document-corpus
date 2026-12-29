# Template name of an ODT is replaced by the name of the program

Fixed in https://github.com/Euro-Office/core/pull/254

A quotation that was created from the template "Quotation painters" with the program "Sample Writer 4.2". Both names are in the document properties, the page itself looks right.

## Steps

1. Convert the file to DOCX
2. Look at the property `Template` in `docProps/app.xml`

- Expected: "Quotation painters"
- Actual: "Sample Writer 4.2"

## Versions

- Reproduced with 9.3.1-beta.1 (conversion to DOCX)
- Correct with the development build of 2026-12-27. The fix is on main and not in a 9.3 release

## How the file was made

Written by `scripts/bugs/core-254-odt-template-name-property.py` (AI-assisted, Python standard library only, same bytes on every run). All names, addresses and data are made up.
