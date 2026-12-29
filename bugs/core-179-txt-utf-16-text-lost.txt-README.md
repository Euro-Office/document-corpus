# UTF-16 text file opens almost empty (TXT)

Issue: https://github.com/Euro-Office/core/issues/179, fixed in https://github.com/Euro-Office/core/pull/446

Texts for the signs of a nature trail in English, German, French, Polish and Greek. The file is saved as UTF-16 (little endian) and starts with a byte order mark, like "Unicode" in Windows Notepad.

## Steps

1. Open the file in the editor, or convert it to DOCX or PDF

- Expected: the whole text is there, all letters and accents are right
- Actual: only the letter "N", the first of the file, is left. The editor was not checked

## Versions

- Reproduced with 9.3.1-beta.1 (conversion to PDF)
- Correct with the development build of 2026-12-27. The fix is on main and not in a 9.3 release

## How the file was made

Written by `scripts/bugs/core-179-txt-utf-16-text-lost.py` (AI-assisted, Python standard library only, same bytes on every run). All names, addresses and data are made up.
