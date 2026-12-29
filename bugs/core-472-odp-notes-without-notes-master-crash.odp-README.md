# Presentation with speaker notes but no notes master cannot be saved (ODP)

Fixed in https://github.com/Euro-Office/core/pull/472

Three slides of a safety briefing in a climbing hall, each with speaker notes. The master page has no notes page of its own, some programs leave it out.

## Steps

1. Open the file in the editor
2. Save it, or download it as PPTX or ODP

- Expected: the file is saved, the notes are still there
- Actual: the converter crashes and writes no file. Opening the file and converting it directly to PPTX, ODP or PDF works. The crash was seen by converting the file to the editor format and from there to PPTX and ODP, the editor itself was not checked

## Versions

- Reproduced with 9.3.1-beta.1 (editor format to PPTX and ODP)
- Correct with the development build of 2026-12-27. The fix is on main and not in a 9.3 release

## How the file was made

Written by `scripts/bugs/core-472-odp-notes-without-notes-master-crash.py` (AI-assisted, Python standard library only, same bytes on every run). All names, addresses and data are made up.
