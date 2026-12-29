# Header and footer appear on a page whose style has none

Fixed in https://github.com/Euro-Office/core/pull/365

Course information with a header and a footer, followed by a registration form. The form has a page style of its own without header and footer.

## Steps

1. Open the file in the editor, or convert it to PDF or DOCX
2. Look at page 2

- Expected: the page with the form has no header and no footer
- Actual: the form page repeats "Sampletown Evening School" at the top and the office hours at the bottom

## Versions

- Reproduced with 9.3.1-beta.1 (conversion to PDF and DOCX)
- Correct with the development build of 2026-12-27. The fix is on main and not in a 9.3 release

## How the file was made

Written by `scripts/bugs/core-365-odt-footer-repeated-on-form-page.py` (AI-assisted, Python standard library only, same bytes on every run). All names, addresses and data are made up.
