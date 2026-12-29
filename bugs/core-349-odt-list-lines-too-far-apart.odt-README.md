# Space between lines of the same style appears in an ODT

Fixed in https://github.com/Euro-Office/core/pull/349

A recipe. The paragraph style of the ingredients has a space of 0.6 cm below, which is left out between two paragraphs of that style (contextual spacing).

## Steps

1. Open the file in the editor, or convert it to PDF
2. Look at the lists "Ingredients" and "Topping"

- Expected: the lines stand close together, the space follows only the last line of each list
- Actual: there is a gap of 0.6 cm after every ingredient. The converted DOCX does not have the setting

## Versions

- Reproduced with 9.3.1-beta.1 (conversion to DOCX and PDF)
- Correct with the development build of 2026-12-27. The fix is on main and not in a 9.3 release

## How the file was made

Written by `scripts/bugs/core-349-odt-list-lines-too-far-apart.py` (AI-assisted, Python standard library only, same bytes on every run). All names, addresses and data are made up.
