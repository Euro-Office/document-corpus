# RTF file with form fields crashes the converter

Fixed in https://github.com/Euro-Office/core/pull/471

A course registration form with five text fields, two drop-down lists and three check boxes, stored as legacy form fields like Word writes them.

## Steps

1. Open the file in the editor, or convert it to DOCX or PDF

- Expected: the form opens on one page. The fields show their values (for example "Bob" and "Watercolour for beginners"), the first and the third box are ticked
- Actual: the conversion aborts and the file does not open

## Versions

- Reproduced with 9.3.1-beta.1 (conversion to DOCX and PDF)
- First fixed in 9.3.9, checked with 9.3.10 and the development build of 2026-12-27

## How the file was made

Written by `scripts/bugs/core-471-rtf-form-fields-crash.py` (AI-assisted, Python standard library only, same bytes on every run). All names, addresses and data are made up.
