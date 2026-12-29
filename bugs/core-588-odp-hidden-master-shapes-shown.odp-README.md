# Slide that hides the master shapes shows them (ODP)

Fixed in https://github.com/Euro-Office/core/pull/588

Three slides for the photo evening of a club. The master page has a red bar and a "Photo Club" badge. The first slide has a dark background of its own and hides both.

## Steps

1. Convert the file to PPTX or PDF, or open it in the presentation editor
2. Look at the first slide

- Expected: the first slide shows only the title on the dark background. The other two slides have the bar and the badge
- Actual: the bar and the badge are on the first slide as well. The editor was not checked

## Versions

- Reproduced with 9.3.1-beta.1 (conversion to PPTX and PDF)
- Correct with the development build of 2026-12-27. The fix is on main and not in a 9.3 release

## How the file was made

Written by `scripts/bugs/core-588-odp-hidden-master-shapes-shown.py` (AI-assisted, Python standard library only, same bytes on every run). All names, addresses and data are made up.
