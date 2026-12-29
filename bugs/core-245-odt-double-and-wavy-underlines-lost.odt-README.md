# Double and wavy underlines of an ODT are lost

Fixed in https://github.com/Euro-Office/core/pull/245

A worksheet of a language course. Five words have a red wavy underline, the total of a bill has a double underline.

## Steps

1. Open the file in the editor, or convert it to DOCX or PDF
2. Look at the words in "Correct the letter" and at the total 983.00

- Expected: five wavy underlines and one double underline. In the DOCX, they are `wave` and `double`
- Actual: nothing is underlined. The DOCX has the values `wavy` and `dbl`, which do not exist in this format

## Versions

- Reproduced with 9.3.1-beta.1 (conversion to DOCX and PDF)
- Conversion to DOCX correct with the development build of 2026-12-27. Its PDF underlines the words, but with plain single black lines. The fix is on main and not in a 9.3 release

## How the file was made

Written by `scripts/bugs/core-245-odt-double-and-wavy-underlines-lost.py` (AI-assisted, Python standard library only, same bytes on every run). All names, addresses and data are made up.
