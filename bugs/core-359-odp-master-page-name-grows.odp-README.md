# Name of the master page gets longer on every save (ODP)

Fixed in https://github.com/Euro-Office/core/pull/359

Two slides of a beekeeping course. The master page is called "Default".

## Steps

1. Convert the file to PPTX, and the PPTX back to ODP
2. Look at the name of the master page, for example in the master view of LibreOffice
3. Repeat both steps with the new ODP file

- Expected: the name stays "Default"
- Actual: the name is "Default_Default" after the first round, repeated 4 times after the second and 8 times after the third. The editor was not checked

## Versions

- Reproduced with 9.3.1-beta.1 (conversion to PPTX and back to ODP, three rounds)
- Correct with the development build of 2026-12-27. The fix is on main and not in a 9.3 release

## How the file was made

Written by `scripts/bugs/core-359-odp-master-page-name-grows.py` (AI-assisted, Python standard library only, same bytes on every run). All names, addresses and data are made up.
