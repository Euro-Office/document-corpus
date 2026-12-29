# Page picture of an ODT and the colour of a later page (not reproduced)

Fixed in https://github.com/Euro-Office/core/pull/426

The flyer of a hiking week. The first page has a picture as background and no page colour. The landscape page after it has a grey page colour.

## Steps

1. Open the file in the editor, or convert it to DOCX or PDF
2. Look at the background of page 1

- Expected: page 1 shows the picture with the hills. A DOCX has only one background for all pages, so page 2 shows the picture as well
- Actual: according to the pull request, the grey of page 2 is used for all pages and the picture is missing

## Versions

- Not reproduced: 9.3.1-beta.1 does not turn page 1 grey. Its DOCX has the picture, its PDF has a white page 1
- The development build of 2026-12-27 shows the picture in DOCX and PDF. The fix is on main and not in a 9.3 release
- Kept as a regression sample, because it has the page styles that the fix is about

## How the file was made

Written by `scripts/bugs/core-426-odt-first-page-picture-and-grey-page.py` (AI-assisted, Python standard library only, same bytes on every run). All names, addresses and data are made up.
