# Only one of five tracked format changes is left when a DOCX is saved as ODT

Issue: https://github.com/Euro-Office/core/issues/517, fixed in https://github.com/Euro-Office/core/pull/534

A draft of garden rules. Five pieces of text were set in bold while changes were tracked. All five changes have the same revision number.

## Steps

1. Convert the file to ODT and open the result in LibreOffice
2. Look at the tracked changes

- Expected: five format changes by Bob Example, each with an ID of its own
- Actual: LibreOffice shows only the first change ("early April"). All five changes in the ODT have the ID `ct7`

## Versions

- Reproduced with 9.3.1-beta.1 (conversion to ODT, shown with LibreOffice)
- Correct with the development build of 2026-12-27. The fix is on main and not in a 9.3 release

## How the file was made

Written by `scripts/bugs/core-517-docx-format-changes-share-one-id.py` (AI-assisted, Python standard library only, same bytes on every run). All names, addresses and data are made up.
