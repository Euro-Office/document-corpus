# Stored details of an error lose their value on save (XLSX)

Fixed in https://github.com/Euro-Office/core/pull/377

Savings plans with the interest rate that each one needs. The rate for the piano cannot be calculated, the cell shows #NUM!. The file also stores details of this error, with #NUM! as the value for programs that do not know the details.

## Steps

1. Convert the file to the format of the editor and back to XLSX, which is what opening and saving does
2. Look at `xl/richData/rdrichvalue.xml`

- Expected: `<fb t="e">#NUM!</fb>` is there, as in the original
- Actual: the `fb` element is gone. The cell itself still says #NUM!

## Versions

- Reproduced with 9.3.1-beta.1 (conversion to the editor format and back to XLSX, the editor itself was not checked). The conversion of this file to PDF fails there for another reason, see https://github.com/Euro-Office/sdkjs/pull/236
- Correct with the development build of 2026-12-27. The fix is on main and not in a 9.3 release

## How the file was made

Written by `scripts/bugs/core-377-xlsx-error-details-lose-value.py` (AI-assisted, Python standard library only, same bytes on every run). All names, addresses and data are made up.
