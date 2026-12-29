# Emoji are broken when saving as CSV

Fixed in https://github.com/Euro-Office/core/pull/549

Guest feedback of a campsite. Four of the seven comments contain emoji, the last one contains the word "café".

## Steps

1. Convert the file to CSV (UTF-8) on Linux or macOS
2. Open the CSV file in a text editor

- Expected: the comments are the same as in the sheet
- Actual: the emoji are replaced by wrong or unreadable characters. The "é" in "café" is broken too, it is correct when the sheet has no emoji

## Versions

- Reproduced with 9.3.1-beta.1 on Linux (conversion to CSV)
- Correct with the development build of 2026-12-27. The fix is on main and not in a 9.3 release

## How the file was made

Written by `scripts/bugs/core-549-xlsx-emoji-broken-in-csv.py` (AI-assisted, Python standard library only, same bytes on every run). All names, addresses and data are made up.
