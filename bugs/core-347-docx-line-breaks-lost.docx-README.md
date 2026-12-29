# Line breaks inside a paragraph are lost (DOCX to ODT)

Fixed in https://github.com/Euro-Office/core/pull/347

A notice about a new address. The address blocks, the opening hours and the closing line are single paragraphs with manual line breaks (Shift+Enter), nine breaks in total.

## Steps

1. Convert the file to ODT, or open it in the editor and save it as ODT
2. Look at the address, the opening hours and the end of the letter

- Expected: each part of the address and each day stands on its own line
- Actual: all nine line breaks are gone and the words run together, for example "Example Bicycle Repairs7 Placeholder LaneSampletown"

## Versions

- Reproduced with 9.3.1-beta.1 (conversion to ODT, result checked in LibreOffice)
- Correct with the development build of 2026-12-27. The fix is on main and not in a 9.3 release

## How the file was made

Written by `scripts/bugs/core-347-docx-line-breaks-lost.py` (AI-assisted, Python standard library only, same bytes on every run). All names, addresses and data are made up.
