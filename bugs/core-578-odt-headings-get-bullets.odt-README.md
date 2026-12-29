# Headings get a bullet after an ODT is saved

Fixed in https://github.com/Euro-Office/core/pull/578

A handout on indoor plants with three levels of headings. The heading styles name an empty list style, which is what Writer stores for headings without numbers.

## Steps

1. Convert the file to DOCX and the result back to ODT, or open it in the editor and save it as ODT
2. Open the saved ODT in LibreOffice

- Expected: the headings look as before, without a bullet or number
- Actual: each of the six headings is a list item with a bullet in front of it

The editor was not checked.

## Versions

- Reproduced with 9.3.1-beta.1 (conversion to DOCX and back to ODT, result shown in LibreOffice)
- Correct with the development build of 2026-12-27. The fix is on main and not in a 9.3 release

## How the file was made

Written by `scripts/bugs/core-578-odt-headings-get-bullets.py` (AI-assisted, Python standard library only, same bytes on every run). All names, addresses and data are made up.
