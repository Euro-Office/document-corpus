# Right-to-left text is aligned to the left (PPTX)

Fixed in https://github.com/Euro-Office/sdkjs/pull/343

Opening hours and lending rules of a library in Hebrew, two slides. All paragraphs are marked as right-to-left and set no alignment.

## Steps

1. Open the file in the editor, or convert it to PDF

- Expected: titles and text start at the right edge
- Actual: titles and text stand at the left edge. The editor was not checked. LibreOffice shows them on the left too, PowerPoint was not checked

## Versions

- Reproduced with 9.3.1-beta.1 (conversion to PDF)
- Correct with the development build of 2026-12-27. The fix is on main and not in a 9.3 release

## How the file was made

Written by `scripts/bugs/sdkjs-343-pptx-right-to-left-text-on-the-left.py` (AI-assisted, Python standard library only, same bytes on every run). All names, addresses and data are made up.
