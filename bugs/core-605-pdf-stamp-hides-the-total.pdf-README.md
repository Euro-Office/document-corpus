# Picture with blend mode Multiply hides the text below it

Fixed in https://github.com/Euro-Office/core/pull/605

A paid invoice. The picture of a "PAID" stamp with a white background lies over the total. It uses the blend mode Multiply, so that the text below stays readable.

## Steps

1. Convert the file to PNG

- Expected: the grey background and the amounts can be seen through the stamp, as in other PDF viewers
- Actual: the white background of the stamp covers the amounts, the total cannot be read

## Versions

- Reproduced with 9.3.1-beta.1 (conversion to PNG, the PDF editor was not checked)
- Correct with the development build of 2026-12-27. The fix is on main and not in a 9.3 release

## How the file was made

Written by `scripts/bugs/core-605-pdf-stamp-hides-the-total.py` (AI-assisted, Python standard library only, same bytes on every run). All names, addresses and data are made up.
