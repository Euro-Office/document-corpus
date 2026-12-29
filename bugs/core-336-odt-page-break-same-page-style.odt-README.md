# Page break set through the page style is lost

Fixed in https://github.com/Euro-Office/core/pull/336

Two recipe cards. The style of the recipe title names a page style, which starts a new page. It is the page style that is already in use, and there is no other page break.

## Steps

1. Open the file in the editor, or convert it to PDF or DOCX
2. Look where the second recipe starts

- Expected: two pages, "Potato salad" starts on page 2
- Actual: one page, "Potato salad" follows directly after the first recipe

## Versions

- Reproduced with 9.3.1-beta.1 (conversion to PDF and DOCX)
- Correct with the development build of 2026-12-27. The fix is on main and not in a 9.3 release

## How the file was made

Written by `scripts/bugs/core-336-odt-page-break-same-page-style.py` (AI-assisted, Python standard library only, same bytes on every run). All names, addresses and data are made up.
