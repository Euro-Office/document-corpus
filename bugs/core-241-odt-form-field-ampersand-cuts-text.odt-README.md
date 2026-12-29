# "&" in a form field of an ODT cuts off the document

Fixed in https://github.com/Euro-Office/core/pull/241

An application for a market stall with input fields and a drop-down list. Some values have an ampersand, for example "Example & Daughters".

## Steps

1. Open the file in the editor, or convert it to PDF
2. Read the text below "Your business"

- Expected: the complete form with all fields, down to the line with the phone number of the market office
- Actual: the text ends after "Name:", everything below is missing. A converted DOCX is not well-formed XML

## Versions

- Reproduced with 9.3.1-beta.1 (conversion to DOCX and PDF)
- Correct with the development build of 2026-12-27. The fix is on main and not in a 9.3 release

## How the file was made

Written by `scripts/bugs/core-241-odt-form-field-ampersand-cuts-text.py` (AI-assisted, Python standard library only, same bytes on every run). All names, addresses and data are made up.
