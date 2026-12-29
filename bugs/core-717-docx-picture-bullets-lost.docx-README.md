# DOCX: picture bullets are shown as dots and lost on save

Reported in https://github.com/Euro-Office/core/issues/717

A list with a picture as bullet shows plain dots. After converting the document to the editor format and back to DOCX, the picture and its link to the list are gone from the file.

## Steps

1. Convert the file to PDF
2. Convert it to the editor format and back to DOCX, look at `word/numbering.xml` and `word/media`

- Expected: a small red and yellow picture in front of each item, and the picture is still in the saved file
- Actual: black dots. The saved file has no `w:numPicBullet`, no `w:lvlPicBulletId` and no picture

## Versions

- Seen with 9.3.1-beta.1 and the development build of 2026-12-29 (file conversion, the editor was not checked)
- Not fixed yet

## How the file was made

Written from scratch by a script (AI-assisted), reduced to the bug. All names and data are made up.
