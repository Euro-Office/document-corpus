# Page gradient of an ODT is turned and starts with the wrong colour in DOCX

Fixed in https://github.com/Euro-Office/core/pull/450

The programme of a summer concert. The page has a gradient from blue at the top to orange at the bottom, and a white page colour behind it.

## Steps

1. Convert the file to DOCX
2. Open the result in Word or LibreOffice

- Expected: blue at the top, orange at the bottom
- Actual: white on the left, orange on the right

Convert to DOCX to see the bug. A PDF does not show it: both builds paint the page in the plain blue of the first colour.

## Versions

- Reproduced with 9.3.1-beta.1 (conversion to DOCX, shown in LibreOffice)
- Correct with the development build of 2026-12-27. The fix is on main and not in a 9.3 release

## How the file was made

Written by `scripts/bugs/core-450-odt-page-gradient-turned.py` (AI-assisted, Python standard library only, same bytes on every run). All names, addresses and data are made up.
