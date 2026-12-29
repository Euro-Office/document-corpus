# Currency symbols change or disappear when an ODS file is saved

Fixed in https://github.com/Euro-Office/core/pull/141

A price list for souvenirs in euros, US dollars and pounds. The currency formats hold only the symbol, without a language or country.

## Steps

1. Convert the file to ODS again, as saving it in the editor does
2. Open the ODS file in LibreOffice

- Expected: the three columns show €, $ and £ (in the checked build with a space after $ and £)
- Actual: the euro column shows a dollar sign (1.20 $ instead of 1.20 €) and the pounds become percentages (102% instead of £1.02). The currency symbols are empty in the saved file. Which symbol LibreOffice shows for an empty one depends on its language. Only the conversion was checked, not the editor

## Versions

- Reproduced with 9.3.1-beta.1 (conversion to ODS, result checked in LibreOffice)
- First fixed in 9.3.5, checked with the development build of 2026-12-27

## How the file was made

Written by `scripts/bugs/core-141-ods-currency-symbols-lost.py` (AI-assisted, Python standard library only, same bytes on every run). All names, addresses and data are made up.
