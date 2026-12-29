# Password of the workbook structure is lost when saved as XLSB (XLSX)

Fixed in https://github.com/Euro-Office/core/pull/468

A shift plan with one sheet per week. The structure of the workbook is protected with a password, so sheets cannot be added, renamed or deleted. The password is `sample`.

## Steps

1. Convert the file to XLSB
2. Convert the result back to XLSX
3. Look at `workbookProtection` in `xl/workbook.xml`

- Expected: the structure is still protected, with the same password data as in the original
- Actual: the password is lost. Read back with 9.3.1-beta.1 the workbook has no protection at all, read back with the development build it is protected with empty password data. The editor was not checked

## Versions

- Reproduced with 9.3.1-beta.1 (conversion to XLSB and back)
- Correct with the development build of 2026-12-27. The fix is on main and not in a 9.3 release

## How the file was made

Written by `scripts/bugs/core-468-xlsx-workbook-password-lost.py` (AI-assisted, Python standard library only, same bytes on every run). All names, addresses and data are made up.
