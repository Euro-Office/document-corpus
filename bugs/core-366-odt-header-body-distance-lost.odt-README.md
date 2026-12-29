# Distance between header and text of an ODT is lost

Fixed in https://github.com/Euro-Office/core/pull/366

Minutes of a parents’ meeting. The page style sets 1.5 cm between the header and the text, and 1 cm between the text and the footer.

## Steps

1. Open the file in the editor, or convert it to PDF or DOCX
2. Look at the space between the grey header bar and the title

- Expected: a gap of 1.5 cm
- Actual: the title sits directly below the header bar and the whole text moves up. The text does not reach the footer, so the distance there cannot be seen

## Versions

- Reproduced with 9.3.1-beta.1 (conversion to PDF and DOCX)
- Correct with the development build of 2026-12-27. The fix is on main and not in a 9.3 release

## How the file was made

Written by `scripts/bugs/core-366-odt-header-body-distance-lost.py` (AI-assisted, Python standard library only, same bytes on every run). All names, addresses and data are made up.
