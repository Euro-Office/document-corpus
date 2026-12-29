# Outline groups are marked open and closed the wrong way round (ODS)

Fixed in https://github.com/Euro-Office/core/pull/600

Library loans per quarter in three row groups. The groups for 2023 and 2024 are closed, the group for 2025 is open. A total follows each group.

## Steps

1. Convert the file to XLSX
2. Look at the `collapsed` marks of the rows in the XLSX file. They decide how the outline buttons are shown

- Expected: only the totals of 2023 and 2024 (rows 9 and 14), the rows after the closed groups, are marked as collapsed
- Actual: the totals have no mark. Instead, the four rows of the open group (rows 15 to 18) are marked as collapsed. The right rows are hidden. The buttons in the editor were not checked

## Versions

- Reproduced with 9.3.1-beta.1 (conversion to XLSX, checked in the content of the XLSX file)
- Correct with the development build of 2026-12-27. The fix is on main and not in a 9.3 release

## How the file was made

Written by `scripts/bugs/core-600-ods-group-buttons-wrong.py` (AI-assisted, Python standard library only, same bytes on every run). All names, addresses and data are made up.
