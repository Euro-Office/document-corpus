# Font name in quotes is not recognised

Fixed in https://github.com/Euro-Office/core/pull/299

A sheet with network settings. Addresses and commands are set in 'DejaVu Sans Mono' as direct formatting, and the file has the name in quotes, as ODF writes names with spaces.

The font DejaVu Sans Mono must be installed to see the difference on the page.

## Steps

1. Open the file in the editor, or convert it to PDF or DOCX
2. Look at the right column of the table and the grey lines

- Expected: the text is shown in the fixed-width font DejaVu Sans Mono
- Actual: the text is shown in a proportional font. In the DOCX the quotes are part of the font name

## Versions

- Reproduced with 9.3.1-beta.1 (conversion to PDF and DOCX)
- Correct with the development build of 2026-12-27. The fix is on main and not in a 9.3 release

## How the file was made

Written by `scripts/bugs/core-299-odt-quoted-font-name.py` (AI-assisted, Python standard library only, same bytes on every run). All names, addresses and data are made up.
