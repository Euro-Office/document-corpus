# Links with more than one query parameter break when an ODT is opened

Fixed in https://github.com/Euro-Office/core/pull/577

A link list for a photo course. Seven of the web addresses have several query parameters, joined with `&`.

## Steps

1. Open the file in the editor, or convert it to DOCX or PDF
2. Look at the target of the first link in the table, not at its text

- Expected: `https://photo.example.org/lessons?week=1&topic=aperture`
- Actual: `https://photo.example.org/lessons?week=1&amp;topic=aperture`. All seven addresses with `&` are changed this way, and saving as ODT keeps the broken targets. The text of the links is right

The page looks the same with and without the bug. The editor was not checked.

## Versions

- Reproduced with 9.3.1-beta.1 (conversion to DOCX and back to ODT)
- Correct with the development build of 2026-12-27. The fix is on main and not in a 9.3 release

## How the file was made

Written by `scripts/bugs/core-577-odt-link-ampersand-escaped-twice.py` (AI-assisted, Python standard library only, same bytes on every run). All names, addresses and data are made up.
