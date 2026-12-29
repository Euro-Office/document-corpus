# Text in Times and Courier is shown in a sans serif font

Fixed in https://github.com/Euro-Office/core/pull/325

An instruction sheet of a computer course. The text uses the font Times, the commands use Courier. Neither font is installed on the server.

## Steps

1. Open the file in the document editor, or convert it to PDF

- Expected: the text is shown in Liberation Serif and the commands in Liberation Mono, the columns of the file list stand below each other
- Actual: everything is shown in Liberation Sans, the columns of the file list are shifted

## Versions

- Reproduced with 9.3.1-beta.1 (conversion to PDF, with the fonts of the server package. The editor was not checked)
- First fixed in 9.3.9, checked with the development build of 2026-12-27

## How the file was made

Written by `scripts/bugs/core-325-docx-times-and-courier-become-sans.py` (AI-assisted, Python standard library only, same bytes on every run). All names, addresses and data are made up.
