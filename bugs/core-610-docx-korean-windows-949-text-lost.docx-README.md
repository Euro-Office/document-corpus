# Korean text is cut off when the document is stored as windows-949 (DOCX)

Fixed in https://github.com/Euro-Office/core/pull/610

A lunch menu in Korean. The main part of the document is stored in the encoding windows-949 instead of UTF-8. The first dish, tom yum soup (똠얌꿍), starts with a letter that the older encoding EUC-KR does not have.

## Steps

1. Convert the file to PDF, or open it in the editor

- Expected: the title, the date, a table with five dishes and two lines below it
- Actual: the document ends at the first dish. One column heading, the other dishes, all prices and the lines below the table are missing. The editor was not checked

## Versions

- Reproduced with 9.3.1-beta.1 (conversion to PDF, on Linux)
- Correct with the development build of 2026-12-27. The fix is on main and not in a 9.3 release
- The pull request also fixes other windows encodings, such as windows-1251, that are read wrongly on macOS. This was not checked

## How the file was made

Written by `scripts/bugs/core-610-docx-korean-windows-949-text-lost.py` (AI-assisted, Python standard library only, same bytes on every run). All names, addresses and data are made up.
