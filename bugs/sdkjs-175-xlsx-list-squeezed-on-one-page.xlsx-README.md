# Long list is squeezed onto one page when printed with options (XLSX)

Fixed in https://github.com/Euro-Office/sdkjs/pull/175 and https://github.com/Euro-Office/sdkjs/pull/292

A plant price list with 89 plants. The sheet does not use "fit to page".

## Steps

1. Convert the file to PDF with the print options `{"spreadsheetLayout":{"ignorePrintArea":true}}` (parameter `m_sJsonParams` of the converter), so that all sheets are printed

- Expected: the list is printed at its normal size on two pages
- Actual: the whole list is made smaller until it fits on one page, the text is tiny. The editor was not checked

## Versions

- Reproduced with 9.3.1-beta.1 (conversion to PDF with print options)
- First fixed in 9.3.9, checked with the development build of 2026-12-27

## How the file was made

Written by `scripts/bugs/sdkjs-175-xlsx-list-squeezed-on-one-page.py` (AI-assisted, Python standard library only, same bytes on every run). All names, addresses and data are made up.
