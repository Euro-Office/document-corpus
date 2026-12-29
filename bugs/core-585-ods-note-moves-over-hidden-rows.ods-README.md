# Note moves up when it covers hidden rows (ODS)

Fixed in https://github.com/Euro-Office/core/pull/585

Heating costs per month. The rows of June to September are hidden. The note "Heating off from May to September" starts in the row of May and ends in the last row, so the hidden rows lie behind it.

## Steps

1. Convert the file to XLSX or PDF, or open it in the spreadsheet editor
2. Look at the note in the column "Remarks"

- Expected: the note starts in the row of May
- Actual: the note starts four rows higher, in the row of January. It is too high and covers the remarks of January and February. In the PDF a strip of the note can end up on a second page. The editor was not checked

## Versions

- Reproduced with 9.3.1-beta.1 (conversion to XLSX and PDF)
- Correct with the development build of 2026-12-27. The fix is on main and not in a 9.3 release

## How the file was made

Written by `scripts/bugs/core-585-ods-note-moves-over-hidden-rows.py` (AI-assisted, Python standard library only, same bytes on every run). All names, addresses and data are made up.
