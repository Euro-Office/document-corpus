# Tracked changes that were hidden in an ODT are shown after converting

Fixed in https://github.com/Euro-Office/core/pull/457 (DOCX) and https://github.com/Euro-Office/sdkjs/pull/282 (PDF)

The rules of a rehearsal room with three deleted passages (one of them replaced by a new sentence), a replaced time and a replaced price. The file was saved while Edit > Track Changes > Show was off, so LibreOffice shows the final text only.

## Steps

1. Convert the file to DOCX and open the result in Word or LibreOffice
2. Convert the file to PDF

- Expected: the final text only, for example "from 9:00 to 22:00" without the deleted "20:00". The changes are still in the DOCX and can be shown there
- Actual: the deleted passages are shown struck through and the insertions underlined

## Versions

- Reproduced with 9.3.1-beta.1 (conversion to DOCX, shown in LibreOffice, and conversion to PDF)
- Conversion to DOCX: correct with the development build of 2026-12-27
- Conversion to PDF: that build still shows the changes, correct with the development build of 2026-12-29
- Both fixes are on main and not in a 9.3 release

## How the file was made

Written by `scripts/bugs/core-457-odt-hidden-changes-shown.py` (AI-assisted, Python standard library only, same bytes on every run). All names, addresses and data are made up.
