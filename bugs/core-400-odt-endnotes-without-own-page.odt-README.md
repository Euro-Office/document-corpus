# Endnotes of an ODT do not get their own page

Fixed in https://github.com/Euro-Office/core/pull/400

An article about a bridge with four endnotes. The page style of the endnotes has a header "Sources".

## Steps

1. Open the file in the editor, or convert it to PDF

- Expected: two pages: the article, then a page with the header "Sources" and the four endnotes
- Actual: one page. The endnotes follow the last paragraph, the header "Sources" is missing

## Versions

- Reproduced with 9.3.1-beta.1 (conversion to PDF)
- Correct with the development build of 2026-12-27. The fix is on main and not in a 9.3 release

## How the file was made

Written by `scripts/bugs/core-400-odt-endnotes-without-own-page.py` (AI-assisted, Python standard library only, same bytes on every run). All names, addresses and data are made up.
