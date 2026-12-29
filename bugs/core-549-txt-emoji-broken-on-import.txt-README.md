# Text file is cut off at the first emoji

Fixed in https://github.com/Euro-Office/core/pull/549

Notes of a running club as plain text (UTF-8). Four lines contain an emoji.

## Steps

1. Convert the file to PDF or DOCX on Linux or macOS, with UTF-8 as encoding

- Expected: the whole text is there, including the emoji
- Actual: the PDF file ends before the first line with an emoji, "1. Spring run". Only the title and the list of names are left. The DOCX file has all lines, but invalid characters in place of the emoji, LibreOffice cannot open it

## Versions

- Reproduced with 9.3.1-beta.1 on Linux (conversion to PDF and DOCX, opening the file in the editor was not checked)
- Correct with the development build of 2026-12-27. The fix is on main and not in a 9.3 release

## How the file was made

Written by `scripts/bugs/core-549-txt-emoji-broken-on-import.py` (AI-assisted, Python standard library only, same bytes on every run). All names, addresses and data are made up.
