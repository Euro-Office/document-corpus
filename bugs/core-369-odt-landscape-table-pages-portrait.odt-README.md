# Landscape page with a table turns into a portrait page

Fixed in https://github.com/Euro-Office/core/pull/369

A report on water levels: a portrait page, a landscape page with a table of 14 columns, and a portrait page that follows directly after the table.

## Steps

1. Open the file in the editor, or convert it to PDF or DOCX
2. Look at page 2

- Expected: page 2 is landscape and shows all columns up to "Mean"
- Actual: page 2 is portrait. The table runs over the page edge, the columns from October on are cut off

## Versions

- Reproduced with 9.3.1-beta.1 (conversion to PDF and DOCX)
- Correct with the development build of 2026-12-27. The fix is on main and not in a 9.3 release

## How the file was made

Written by `scripts/bugs/core-369-odt-landscape-table-pages-portrait.py` (AI-assisted, Python standard library only, same bytes on every run). All names, addresses and data are made up.
