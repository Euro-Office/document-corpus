# Merge fields of an ODT form letter disappear on opening

Fixed in https://github.com/Euro-Office/core/pull/341

A form letter of a housing cooperative. The recipient, the salutation and the appointment table consist of mail merge fields. No data source is connected, so every field shows its column name, for example `<Last name>`.

## Steps

1. Open the file in the editor, or convert it to DOCX or PDF
2. Look at the address, the salutation and the table

- Expected: `<Title> <First name> <Last name>` and the other column names are shown, 14 in total. They are kept as plain text, not as live merge fields
- Actual: all 14 names are gone. The address block is empty, the letter starts with "Dear ,", the right column of the table is empty except for "between and". Saving the file loses them for good

## Versions

- Reproduced with 9.3.1-beta.1 and 9.3.10 (conversion to PDF)
- Correct with the development build of 2026-12-27. The fix is on main and not in a 9.3 release

## How the file was made

Written by `scripts/bugs/core-341-odt-form-letter-merge-fields-lost.py` (AI-assisted, Python standard library only, same bytes on every run). All names, addresses and data are made up.
