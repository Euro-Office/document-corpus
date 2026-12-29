# Slides with the line height "normal" are empty (ODP)

Fixed in https://github.com/Euro-Office/core/pull/248

Two slides with the menu of a canteen. All paragraph styles have the line height "normal".

## Steps

1. Convert the file to PPTX or PDF, or open it in the presentation editor

- Expected: both slides show their text
- Actual: the PDF has two pages without text. The conversion to PPTX reports success, but both slides in it are not well-formed XML. The editor was not checked

## Versions

- Reproduced with 9.3.1-beta.1 (conversion to PPTX and PDF)
- Correct with the development build of 2026-12-27. The fix is on main and not in a 9.3 release

## How the file was made

Written by `scripts/bugs/core-248-odp-normal-line-height-breaks-slide.py` (AI-assisted, Python standard library only, same bytes on every run). All names, addresses and data are made up.
