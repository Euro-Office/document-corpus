# List numbers such as 1.1 get a dot at the end (DOCX to ODT)

Fixed in https://github.com/Euro-Office/core/pull/352

House rules with a two-level numbering. Chapters are numbered 1., 2., 3., the rules in them 1.1, 1.2 and so on, without a dot at the end.

## Steps

1. Convert the file to ODT, or open it in the editor and save it as ODT
2. Look at the numbers of the rules

- Expected: the rules are numbered 1.1, 1.2, 1.3, 2.1 and so on
- Actual: the rules are numbered 1.1., 1.2., 1.3., 2.1. and so on. The chapter numbers are correct

## Versions

- Reproduced with 9.3.1-beta.1 (conversion to ODT, result checked in LibreOffice)
- Correct with the development build of 2026-12-27. The fix is on main and not in a 9.3 release

## How the file was made

Written by `scripts/bugs/core-352-docx-list-number-extra-dot.py` (AI-assisted, Python standard library only, same bytes on every run). All names, addresses and data are made up.
