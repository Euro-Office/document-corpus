# Text without its own font size is drawn at 10 pt in presentations

Reported in https://github.com/Euro-Office/core/issues/720

Text in a text box that sets no font size is shown at 10 pt instead of 18 pt. This happens for ODP files and for the PPTX files converted from them.

## Steps

1. The slide has two text boxes: "No size given" and "Size 18 pt". The default style of the file is 18 pt
2. Convert the file to PDF
3. Convert the file to PPTX, and that file to PDF

- Expected: Both texts have the same size, 18 pt. LibreOffice shows this for the ODP file and for the converted PPTX file
- Actual: "No size given" is 10 pt. The PPTX file has no size for this text and no default size in the master

## Versions

- Seen with 9.3.1-beta.1 and the development build of 2026-12-29 (file conversion, the editor was not checked)
- Not fixed yet

## How the file was made

Written from scratch by a script (AI-assisted), reduced to the bug. All names and data are made up.
