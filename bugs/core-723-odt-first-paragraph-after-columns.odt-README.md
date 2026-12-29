# ODT: the first paragraph after a multi-column section is pulled into the columns

Reported in https://github.com/Euro-Office/core/issues/723

The paragraph that follows a section with columns becomes part of that section. In the converted DOCX the section break stands in this paragraph instead of in the last paragraph of the section.

## Steps

1. Convert the file to PDF
2. Look at the paragraph that starts with "FIRST"

- Expected: it uses the full width of the page, below the two columns
- Actual: it stands in the second column. Only the paragraph after it uses the full width again

## Versions

- Seen with 9.3.1-beta.1 and the development build of 2026-12-29 (file conversion, the editor was not checked)
- Not fixed yet

## How the file was made

Written from scratch by a script (AI-assisted), reduced to the bug. All names and data are made up.
