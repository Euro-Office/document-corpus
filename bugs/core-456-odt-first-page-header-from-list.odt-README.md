# First page of an ODT gets the wrong header when it starts with a list

Fixed in https://github.com/Euro-Office/core/pull/456

The manual of a pond pump. The first page has its own page style with a large header and the address in the footer. The document starts with a numbered heading, which is stored as a list item.

## Steps

1. Open the file in the editor, or convert it to DOCX or PDF
2. Look at the header and footer of page 1

- Expected: the large header "Pond pump EX-300: operating manual" and the footer with the address of Example Pumps. Page 2 has the small header and a page number
- Actual: page 1 has the small header "Pond pump EX-300, operating manual" and the footer "Page 1", like the other pages

## Versions

- Reproduced with 9.3.1-beta.1 (conversion to PDF)
- Correct with the development build of 2026-12-27. The fix is on main and not in a 9.3 release

## How the file was made

Written by `scripts/bugs/core-456-odt-first-page-header-from-list.py` (AI-assisted, Python standard library only, same bytes on every run). All names, addresses and data are made up.
