# ODT: tracked deletion of whole paragraphs loses the paragraph breaks

Reported in https://github.com/Euro-Office/core/issues/722

When a tracked deletion in an ODT covers whole paragraphs, the deleted text is attached to the paragraph before it. The converted DOCX has the deleted text in that one paragraph, with no deleted paragraph mark, so the breaks between the paragraphs are gone.

## Steps

1. Convert the file to PDF or DOCX
2. Look at the struck out text "Deleted two."

- Expected: the deleted text stands in a line of its own, below "First line stays."
- Actual: "First line stays.Deleted two." in one line

## Versions

- Seen with 9.3.1-beta.1 and the development build of 2026-12-29 (file conversion, the editor was not checked)
- Not fixed yet

## How the file was made

Written from scratch by a script (AI-assisted), reduced to the bug. All names and data are made up.
