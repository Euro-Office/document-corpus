# Page header and footer are missing when printed with options (XLSX)

Fixed in https://github.com/Euro-Office/sdkjs/pull/143 and https://github.com/Euro-Office/sdkjs/pull/287

The accounts of a choir on two sheets. Each sheet has a page header ("Sampletown Choir", "Accounts 2026") and a footer with the sheet name and the page number.

## Steps

1. Convert the file to PDF with the print options `{"spreadsheetLayout":{"ignorePrintArea":true}}` (parameter `m_sJsonParams` of the converter), so that all sheets are printed

- Expected: both pages have the header and the footer
- Actual: both pages are printed without header and footer. The editor was not checked

## Versions

- Reproduced with 9.3.1-beta.1 (conversion to PDF with print options)
- First fixed in 9.3.9, checked with the development build of 2026-12-27

## How the file was made

Written by `scripts/bugs/sdkjs-143-xlsx-header-and-footer-missing.py` (AI-assisted, Python standard library only, same bytes on every run). All names, addresses and data are made up.
