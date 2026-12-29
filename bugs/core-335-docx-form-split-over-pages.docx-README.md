# Continuous section breaks start new pages (DOCX to ODT)

Fixed in https://github.com/Euro-Office/core/pull/335

A registration form on one page. The part to fill in is a section of its own between two continuous section breaks, as Word needs it for forms with protected parts.

## Steps

1. Convert the file to ODT, or open it in the editor and save it as ODT
2. Look at the number of pages

- Expected: the form stays on one page
- Actual: the form has three pages, every section starts on a new one

## Versions

- Reproduced with 9.3.1-beta.1 (conversion to ODT, result checked in LibreOffice)
- Correct with the development build of 2026-12-27. The fix is on main and not in a 9.3 release

## How the file was made

Written by `scripts/bugs/core-335-docx-form-split-over-pages.py` (AI-assisted, Python standard library only, same bytes on every run). All names, addresses and data are made up.
