# Space between paragraphs is too small in a DOCX that adds up both spaces

Fixed in https://github.com/Euro-Office/sdkjs/pull/191

House rules of a youth hostel. The headings have 12 pt above, the texts 12 pt below. The compatibility setting `doNotUseHTMLParagraphAutoSpacing` in the file says that both spaces are added up.

https://github.com/Euro-Office/core/pull/348 is about the same setting, but about converting between DOCX and ODT. This file shows the layout of a DOCX file.

## Steps

1. Convert the file to PDF, or open it in the document editor
2. Compare the space above the headings with Word or LibreOffice

- Expected: 24 pt between a text and the next heading, as in LibreOffice
- Actual: only 12 pt, the larger of the two spaces counts alone. The space between a heading and its text is too small in the same way

## Versions

- Reproduced with 9.3.1-beta.1 (conversion to PDF, the editor was not checked)
- First fixed in 9.3.9, checked with the development build of 2026-12-27

## How the file was made

Written by `scripts/bugs/sdkjs-191-docx-space-between-rules-too-small.py` (AI-assisted, Python standard library only, same bytes on every run). All names, addresses and data are made up.
