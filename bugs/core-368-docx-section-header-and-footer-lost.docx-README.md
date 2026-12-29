# Header, footer and page break of a DOCX section are lost when saved as ODT

Fixed in https://github.com/Euro-Office/core/pull/368

A course handout with two sections on separate pages. Each section has its own header and footer: "Handout for participants" on page 1, "Instructor only, do not hand out" on page 2.

## Steps

1. Convert the file to ODT and open the result in LibreOffice

- Expected: two pages, each with its own header and footer
- Actual: one page. The second section follows the first one directly, and the page has the header and footer of the second section

## Versions

- Reproduced with 9.3.1-beta.1 (conversion to ODT, shown with LibreOffice)
- Correct with the development build of 2026-12-27. The fix is on main and not in a 9.3 release

## How the file was made

Written by `scripts/bugs/core-368-docx-section-header-and-footer-lost.py` (AI-assisted, Python standard library only, same bytes on every run). All names, addresses and data are made up.
