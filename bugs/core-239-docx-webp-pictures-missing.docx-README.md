# WebP pictures are shown as black boxes

Fixed in https://github.com/Euro-Office/core/pull/239

A short travel report with two pictures in WebP format, a drawing of a lake and a height profile.

## Steps

1. Open the file in the document editor, or convert it to PDF

- Expected: both pictures are shown
- Actual: two black rectangles in the size of the pictures

## Versions

- Reproduced with 9.3.1-beta.1 (conversion to PDF, the editor was not checked)
- Correct with the development build of 2026-12-27. The fix is on main and not in a 9.3 release

## How the file was made

Written by `scripts/bugs/core-239-docx-webp-pictures-missing.py` (AI-assisted, Python standard library only, same bytes on every run). All names, addresses and data are made up.
