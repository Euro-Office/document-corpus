# Comments that mark no text are lost when an ODT is edited and saved

Fixed in https://github.com/Euro-Office/core/pull/564

The draft programme of a street fair with three comments: at the title, in the table and in the last part. Each one was inserted at a point, without selecting text.

## Steps

1. Open the file in the editor
2. Type something, for example a new paragraph at the end
3. Save the file as ODT or DOCX and open the result

- Expected: the comments of Alice, Bob and Carol Example are still there
- Actual: all three comments are gone

A plain conversion without a change in between keeps the comments. The browser editor was not checked.

## Versions

- Reproduced with 9.3.1-beta.1 (opened, changed and saved as ODT and DOCX with a Document Builder script)
- Correct with the development build of 2026-12-27. The fix is on main and not in a 9.3 release

## How the file was made

Written by `scripts/bugs/core-564-odt-comments-without-range-lost.py` (AI-assisted, Python standard library only, same bytes on every run). All names, addresses and data are made up.
