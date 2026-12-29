# Cropped picture shows the wrong part (RTF)

Fixed in https://github.com/Euro-Office/core/pull/82

A tree inspection report with a floating photo. 30 percent of the photo are cropped on the left and 5 percent on the right.

## Steps

1. Open the file in the editor, or convert it to DOCX or PDF
2. Look at the photo

- Expected: the whole tree is in the picture, with a strip of the red shed on the right. The grey wall on the left is cropped away
- Actual: the wall is visible, the tree is cut off on the right and the shed is missing. The left crop is used for the right side and the right crop for the top. LibreOffice ignores the cropping and shows the whole photo. The editor was not checked

## Versions

- Reproduced with 9.3.1-beta.1 (conversion to PDF and DOCX)
- Correct with the development build of 2026-12-27. The fix is on main and not in a 9.3 release

## How the file was made

Written by `scripts/bugs/core-82-rtf-cropped-picture-wrong-side.py` (AI-assisted, Python standard library only, same bytes on every run). All names, addresses and data are made up.
