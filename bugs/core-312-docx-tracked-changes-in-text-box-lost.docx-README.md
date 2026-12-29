# Tracked changes in old text boxes are lost with their text

Fixed in https://github.com/Euro-Office/core/pull/312

A programme leaflet with tracked changes. One replacement is in the normal text, the others are in two old VML text boxes: "car park" becomes "north gate", "Alice" becomes "Carol", and the line "11:45 Coffee in the barn" is new.

## Steps

1. Open the file in the document editor, or convert it to PDF
2. Look at the boxes "Morning" and "Afternoon"

- Expected: inserted and deleted text is shown with its marks, in the boxes as well as in the sentence above them
- Actual: the sentence above is correct. In the boxes the inserted and the deleted text is gone: "meet at the", "Guided tour with Example", no coffee break. Converting the file to the format of the editor and back to DOCX loses the text for good

## Versions

- Reproduced with 9.3.1-beta.1 (conversion to PDF, the editor was not checked)
- Correct with the development build of 2026-12-27. The fix is on main and not in a 9.3 release

## How the file was made

Written by `scripts/bugs/core-312-docx-tracked-changes-in-text-box-lost.py` (AI-assisted, Python standard library only, same bytes on every run). All names, addresses and data are made up.
