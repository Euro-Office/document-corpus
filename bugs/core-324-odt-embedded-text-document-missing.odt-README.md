# Text document embedded in an ODT is not shown

Fixed in https://github.com/Euro-Office/core/pull/324

A memo to caretakers. The notice for the front doors is embedded as a text document, with a picture of it as replacement image (WMF).

## Steps

1. Open the file in the editor, or convert it to PDF or DOCX
2. Look at the place between the two parts of the text

- Expected: the notice "Water supply interrupted" in a frame. The DOCX contains it as an embedded Word document
- Actual: an empty line, the DOCX contains neither the picture nor the embedded document

## Versions

- Reproduced with 9.3.1-beta.1 (conversion to PDF and DOCX)
- Correct with the development build of 2026-12-27. The fix is on main and not in a 9.3 release

## How the file was made

Written by `scripts/bugs/core-324-odt-embedded-text-document-missing.py` (AI-assisted, Python standard library only, same bytes on every run). All names, addresses and data are made up.
