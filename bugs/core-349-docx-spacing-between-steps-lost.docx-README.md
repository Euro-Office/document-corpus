# Space between list steps of a DOCX is lost when saved as ODT

Fixed in https://github.com/Euro-Office/core/pull/349

Instructions for a coffee machine. The style of the short list leaves out the space between its lines (contextual spacing). The style of the steps is based on it and turns that setting off.

## Steps

1. Convert the file to ODT and open the result in LibreOffice
2. Look at the steps in "Making coffee"

- Expected: there is a space between the steps, but not between the lines of "What you need"
- Actual: the steps stand close together as well. The ODT has contextual spacing turned on for both styles

## Versions

- Reproduced with 9.3.1-beta.1 (conversion to ODT, shown with LibreOffice)
- Correct with the development build of 2026-12-27. The fix is on main and not in a 9.3 release

## How the file was made

Written by `scripts/bugs/core-349-docx-spacing-between-steps-lost.py` (AI-assisted, Python standard library only, same bytes on every run). All names, addresses and data are made up.
