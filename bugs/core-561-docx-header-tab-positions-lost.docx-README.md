# Tab positions in the header and footer are lost when saving a DOCX

Fixed in https://github.com/Euro-Office/core/pull/561

A rehearsal plan of a choir. The header has a part at the left, in the centre and at the right margin, the footer a part at the left and the page number at the right. They are placed with alignment tabs ("Insert alignment tab" in Word), three in total.

## Steps

1. Convert the file to the format of the editor and back to DOCX, which is what opening and saving does
2. Look at the header and footer of the result, or at `w:ptab` in `word/header1.xml` and `word/footer1.xml`

- Expected: all three alignment tabs are kept, with their alignment and the dotted line in the footer
- Actual: all three are gone, the parts of the header become one string: "Sampletown ChoirRehearsal planSpring 2026"

## Versions

- Reproduced with 9.3.1-beta.1 (conversion to the editor format and back to DOCX, the editor itself was not checked)
- Correct with the development build of 2026-12-27. The fix is on main and not in a 9.3 release
- The PDF conversion still ignores alignment tabs in the development build: the parts of the header follow each other without a gap. Only keeping them in the file is fixed

## How the file was made

Written by `scripts/bugs/core-561-docx-header-tab-positions-lost.py` (AI-assisted, Python standard library only, same bytes on every run). All names, addresses and data are made up.
