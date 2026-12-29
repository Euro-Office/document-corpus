# Chapter name in the page header becomes a bibliography field

Fixed in https://github.com/Euro-Office/core/pull/286

A handbook for volunteers with two chapters. The page header shows the name of the current chapter through a field.

The PDF shows the stored text "Your first day" on both pages with and without the fix. LibreOffice shows "Walking the dogs" on page 2.

## Steps

1. Convert the file to DOCX
2. Look at the field in the page header, for example in `word/header1.xml`, or update the fields in Word

- Expected: a STYLEREF field for the style "Heading 1"
- Actual: a BIBLIOGRAPHY field, so an update of the fields replaces the chapter name. Updating in Word was not checked

## Versions

- Reproduced with 9.3.1-beta.1 (conversion to DOCX)
- Correct with the development build of 2026-12-27. The fix is on main and not in a 9.3 release

## How the file was made

Written by `scripts/bugs/core-286-odt-chapter-name-in-header.py` (AI-assisted, Python standard library only, same bytes on every run). All names, addresses and data are made up.
