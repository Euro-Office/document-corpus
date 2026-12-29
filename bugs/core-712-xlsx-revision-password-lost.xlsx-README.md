# Password for the change history of a workbook is lost on save

Reported in https://github.com/Euro-Office/core/issues/712

A shared workbook can protect its change history with a password. After saving, the password data and the lock of the history are gone. The password for the workbook structure is kept.

## Steps

1. The workbook has `workbookProtection` with a structure password and a revisions password, `lockStructure="1"` and `lockRevision="1"`
2. Open it in the spreadsheet editor and save it as XLSX (tested by converting to the editor format and back), or convert it to XLSB and back
3. Look at `workbookProtection` in `xl/workbook.xml`

- Expected: The attributes `revisionsAlgorithmName`, `revisionsHashValue`, `revisionsSaltValue`, `revisionsSpinCount` and `lockRevision` are kept
- Actual: All five are missing. With 9.3.1-beta.1 the way through XLSB loses the whole element

## Versions

- Seen with 9.3.1-beta.1 and the development build of 2026-12-29 (file conversion, the editor was not checked)
- Not fixed yet

## How the file was made

Written from scratch by a script (AI-assisted), reduced to the bug. All names and data are made up.
