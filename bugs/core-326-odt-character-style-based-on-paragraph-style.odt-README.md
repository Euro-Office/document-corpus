# Character style of an ODT is based on a paragraph style in the DOCX

Fixed in https://github.com/Euro-Office/core/pull/326

A plant care sheet. The plant names use a character style without a parent style. The page looks right with and without the fix, the difference is in the styles of the DOCX.

## Steps

1. Convert the file to DOCX
2. Look at the character style "Plant name" in `word/styles.xml`

- Expected: the style is not based on another style
- Actual: the style is based on the default paragraph style, which is a style of another type

## Versions

- Reproduced with 9.3.1-beta.1 (conversion to DOCX)
- Correct with the development build of 2026-12-27. The fix is on main and not in a 9.3 release

## How the file was made

Written by `scripts/bugs/core-326-odt-character-style-based-on-paragraph-style.py` (AI-assisted, Python standard library only, same bytes on every run). All names, addresses and data are made up.
