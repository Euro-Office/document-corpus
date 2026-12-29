# Formula in a colour scale becomes 0 in XLSB (XLSX)

Fixed in https://github.com/Euro-Office/core/pull/481

The electricity use of a school per month. The middle colour of the colour scale is set by a formula, the monthly target in cell B3.

## Steps

1. Convert the file to XLSB
2. Convert the result back to XLSX
3. Open the result in LibreOffice, or look at `cfvo` in `xl/worksheets/sheet1.xml`

- Expected: months below the target of 3,000 kWh are green, the others are yellow to red. The middle value is `$B$3`
- Actual: the middle value is 0, so no month is green and summer months such as July are orange. The PDF made from the XLSB file still has the right colours. The editor was not checked

## Versions

- Reproduced with 9.3.1-beta.1 (conversion to XLSB and back)
- Correct with the development build of 2026-12-27. The fix is on main and not in a 9.3 release

## How the file was made

Written by `scripts/bugs/core-481-xlsx-colour-scale-target-lost.py` (AI-assisted, Python standard library only, same bytes on every run). All names, addresses and data are made up.
