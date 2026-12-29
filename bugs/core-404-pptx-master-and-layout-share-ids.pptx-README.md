# Saving as ODP writes the same shape id twice (PPTX)

Fixed in https://github.com/Euro-Office/core/pull/404

Three slides of a bicycle repair course. The slide master has a bar and a badge, the layout has a title and a text placeholder. As in most presentations, both number their shapes from 2.

## Steps

1. Convert the file to ODP
2. Check `styles.xml` in the ODP file, for example with `xmllint --noout styles.xml`

- Expected: all four shapes on the master page have their own id, xmllint prints nothing
- Actual: the bar and the title share `id1`, the badge and the text share `id2`, xmllint reports "ID id1 already defined" and the same for id2. The slides look the same in LibreOffice. Saving from the editor was not checked

## Versions

- Reproduced with 9.3.1-beta.1 (conversion to ODP)
- Correct with the development build of 2026-12-27. The fix is on main and not in a 9.3 release

## How the file was made

Written by `scripts/bugs/core-404-pptx-master-and-layout-share-ids.py` (AI-assisted, Python standard library only, same bytes on every run). All names, addresses and data are made up.
