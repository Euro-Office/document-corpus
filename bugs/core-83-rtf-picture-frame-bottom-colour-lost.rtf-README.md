# Bottom colour of a picture frame is lost when saved as RTF

Fixed in https://github.com/Euro-Office/core/pull/83, in 9.3 with https://github.com/Euro-Office/core/pull/498

An information sheet of a paint workshop. The picture of the sample card stands in the line of text and has a red frame, set as one line colour.

## Steps

1. Convert the file to RTF
2. Search for `bordertopcolor` and its neighbours in the result

- Expected: the red (2832832) is written for all four sides: top, left, bottom and right
- Actual: `borderbottomcolor` is missing, only three sides have a colour. The difference is only in the file: the frame is not drawn in the PDF with either version. The editor was not checked

## Versions

- Reproduced with 9.3.1-beta.1 (conversion to RTF)
- First fixed in 9.3.9, checked with the development build of 2026-12-27

## How the file was made

Written by `scripts/bugs/core-83-rtf-picture-frame-bottom-colour-lost.py` (AI-assisted, Python standard library only, same bytes on every run). All names, addresses and data are made up.
