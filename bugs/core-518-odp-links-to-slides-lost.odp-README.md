# Text links to other slides are lost (ODP)

Issue: https://github.com/Euro-Office/core/issues/518, fixed in https://github.com/Euro-Office/core/pull/545

Slides for a parents evening. The line "Go to: Timetable | Class trip | Homework" at the bottom of the first slide links to the other three slides. The line has no formatting of its own, links in text with a font size or colour were kept.

## Steps

1. Convert the file to PPTX, or open it in the presentation editor
2. Look at the last line of the first slide

- Expected: "Timetable", "Class trip" and "Homework" are links to slides 2, 3 and 4
- Actual: the three words are plain text. The editor was not checked

## Versions

- Reproduced with 9.3.1-beta.1 (conversion to PPTX and PDF)
- Correct with the development build of 2026-12-27. The fix is on main and not in a 9.3 release
- The line is shown smaller than in LibreOffice by both builds, that is a different problem

## How the file was made

Written by `scripts/bugs/core-518-odp-links-to-slides-lost.py` (AI-assisted, Python standard library only, same bytes on every run). All names, addresses and data are made up.
