# Formulas with brackets in table column names show #NAME? (XLSX)

Fixed in https://github.com/Euro-Office/sdkjs/pull/419

Electricity readings of a sports hall. The table "Readings" has the columns "Month", "Use [kWh]" and "Cost [EUR]". The formulas below the table use these names, for example `SUM(Readings[Use '[kWh']])`. The file has no stored results, so they are calculated on opening.

## Steps

1. Convert the file to PDF
2. Look at the four results below the table

- Expected: 20,695 kWh, 6,415.45 EUR, 4,120 kWh and 8 months. LibreOffice shows the same
- Actual: the three formulas with brackets in the column name show `#NAME?`. Only the count of the column "Month" is right. The editor was not checked

## Versions

- Reproduced with 9.3.1-beta.1 (conversion to PDF)
- Correct with the development build of 2026-12-27. The fix is on main and not in a 9.3 release

## How the file was made

Written by `scripts/bugs/sdkjs-419-xlsx-table-columns-with-brackets-name-error.py` (AI-assisted, Python standard library only, same bytes on every run). All names, addresses and data are made up.
