# Title and description of a picture are lost when saving as ODT

Issue: https://github.com/Euro-Office/core/issues/516, fixed in https://github.com/Euro-Office/core/pull/542

A notice of an allotment club with a plan of the plots. The picture has a title and a description for screen readers.

## Steps

1. Convert the file to DOCX and the result back to ODT, or open it in the editor and save it as ODT
2. Open the saved ODT in LibreOffice, right-click the plan and choose Properties, tab Options

- Expected: title "Plan of the garden: paths & plots" and the description "Six plots in two rows of three. ..."
- Actual: title and description are empty

The DOCX in between still has both texts. The page looks the same with and without the bug. The editor was not checked.

## Versions

- Reproduced with 9.3.1-beta.1 (conversion to DOCX and back to ODT)
- Correct with the development build of 2026-12-27. The fix is on main and not in a 9.3 release

## How the file was made

Written by `scripts/bugs/core-516-odt-image-alt-text-lost.py` (AI-assisted, Python standard library only, same bytes on every run). All names, addresses and data are made up.
