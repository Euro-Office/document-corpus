# Table of a DOCX no longer starts on a new page when saved as ODT

Fixed in https://github.com/Euro-Office/core/pull/460

A tender for a kitchen renovation. The price table is to be returned as a separate page. The page break belongs to the first paragraph of its first cell ("Page break before").

## Steps

1. Convert the file to ODT and open the result in LibreOffice

- Expected: two pages, the price table starts on page 2
- Actual: one page, the price table follows the text

## Versions

- Reproduced with 9.3.1-beta.1 (conversion to ODT, shown with LibreOffice)
- Correct with the development build of 2026-12-27. The fix is on main and not in a 9.3 release

## How the file was made

Written by `scripts/bugs/core-460-docx-table-page-break-lost.py` (AI-assisted, Python standard library only, same bytes on every run). All names, addresses and data are made up.
