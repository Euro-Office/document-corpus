# Verdana is replaced by a narrower font (DOCX)

Fixed in https://github.com/Euro-Office/core/pull/591 and https://github.com/Euro-Office/sdkjs/pull/360

House rules of a holiday flat, one page in Verdana. The last paragraph is in Trebuchet MS. The server has neither font and has to pick a similar one.

## Steps

1. Convert the file to PDF on a server with the fonts of the Document Server only
2. Look at the line breaks and at the fonts in the PDF, for example with `pdffonts`

- Expected: fonts of about the same width: DejaVu Sans for Verdana, DejaVu Sans Condensed for Trebuchet MS. The first line of "Arrival" ends with "the code is"
- Actual: Open Sans for Verdana and Liberation Sans for Trebuchet MS. Text in Open Sans is about 9 % narrower, the first line of "Arrival" ends with "the code is sent to you". The editor was not checked

## Versions

- Reproduced with 9.3.1-beta.1 (conversion to PDF)
- Correct with the development build of 2026-12-27. The fix is on main and not in a 9.3 release
- Tahoma and Segoe UI are not in this file

## How the file was made

Written by `scripts/bugs/core-591-docx-verdana-replaced-by-narrow-font.py` (AI-assisted, Python standard library only, same bytes on every run). All names, addresses and data are made up.
