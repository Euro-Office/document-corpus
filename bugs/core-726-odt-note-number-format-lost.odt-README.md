# ODT: number format of footnotes and endnotes is lost, 1, 2, 3 becomes i, ii, iii

Reported in https://github.com/Euro-Office/core/issues/726

The number format chosen for notes in an ODT is ignored. Endnotes always become i, ii, iii and footnotes always 1, 2, 3. The converted DOCX has no number format for notes at all. `core-726-odt-note-number-format-lost-footnotes.odt` shows it for footnotes with letters.

## Steps

1. Convert the file to PDF
2. Look at the numbers of the three endnotes

- Expected: endnotes 1, 2, 3
- Actual: endnotes i, ii, iii

## Versions

- Seen with 9.3.1-beta.1 and the development build of 2026-12-29 (file conversion, the editor was not checked)
- Not fixed yet

## How the file was made

Written from scratch by a script (AI-assisted), reduced to the bug. All names and data are made up.
