# Page picture of an ODT is lost when the page colour is transparent

Fixed in https://github.com/Euro-Office/core/pull/425

A swimming certificate. A blue frame and waves are the background picture of the page. The page colour is transparent, which is what Writer stores for a page picture.

## Steps

1. Open the file in the editor, or convert it to DOCX or PDF

- Expected: a page with a blue frame and waves at the bottom
- Actual: the text stands on an empty white page

## Versions

- Reproduced with 9.3.1-beta.1 (conversion to PDF and to DOCX)
- Correct with the development build of 2026-12-27. The fix is on main and not in a 9.3 release

## How the file was made

Written by `scripts/bugs/core-425-odt-page-picture-lost.py` (AI-assisted, Python standard library only, same bytes on every run). All names, addresses and data are made up.
