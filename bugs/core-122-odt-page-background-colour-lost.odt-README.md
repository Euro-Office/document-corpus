# Background colour of an ODT page is lost

Fixed in https://github.com/Euro-Office/core/pull/122 and https://github.com/Euro-Office/sdkjs/pull/61

A lunch menu on a cream-coloured page. The colour belongs to the page style "Menu", the default page style has none.

## Steps

1. Open the file in the editor, or convert it to DOCX or PDF

- Expected: the page is cream-coloured (`#fbf0d9`)
- Actual: the page is white

## Versions

- Reproduced with 9.3.1-beta.1 (conversion to DOCX and PDF)
- First fixed in 9.3.4, checked with the development build of 2026-12-27

## How the file was made

Written by `scripts/bugs/core-122-odt-page-background-colour-lost.py` (AI-assisted, Python standard library only, same bytes on every run). All names, addresses and data are made up.
