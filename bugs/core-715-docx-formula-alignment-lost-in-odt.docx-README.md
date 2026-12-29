# DOCX to ODT: alignment of formulas on a line of their own is lost

Reported in https://github.com/Euro-Office/core/issues/715

Formulas on a line of their own are centred in Word unless another alignment is set. In the converted ODT the alignment is gone.

## Steps

1. Convert the file to ODT
2. Open the ODT in LibreOffice

- Expected: the first two formulas are centred, the third is on the right, the fourth on the left
- Actual: all four are on the left in LibreOffice. When the ODT is opened in Euro-Office, all four are centred

## Versions

- Seen with 9.3.1-beta.1 and the development build of 2026-12-29 (file conversion, the editor was not checked)
- Not fixed yet

## How the file was made

Written from scratch by a script (AI-assisted), reduced to the bug. All names and data are made up.
