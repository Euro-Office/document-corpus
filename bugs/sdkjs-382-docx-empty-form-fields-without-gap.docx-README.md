# Empty form fields in a sentence take no space

Fixed in https://github.com/Euro-Office/sdkjs/pull/382

A consent form for a class trip with six plain text content controls in the sentences. They are marked as showing placeholder text, but have no content at all, as some programs write them.

## Steps

1. Open the file in the document editor, or convert it to PDF

- Expected: each empty field takes some space, so that the reader sees where something is missing
- Actual: the fields have no width: "My child , born on , may take part in the trip."

## Versions

- Reproduced with 9.3.1-beta.1 (conversion to PDF, the editor was not checked. LibreOffice shows no space either)
- Correct with the development build of 2026-12-27. The fix is on main and not in a 9.3 release

## How the file was made

Written by `scripts/bugs/sdkjs-382-docx-empty-form-fields-without-gap.py` (AI-assisted, Python standard library only, same bytes on every run). All names, addresses and data are made up.
