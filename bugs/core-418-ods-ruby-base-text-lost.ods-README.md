# Words with ruby text disappear from cells (ODS)

Fixed in https://github.com/Euro-Office/core/pull/418

A word list for travellers. The Japanese words have their reading above them as ruby text, in the cells and in the page header. A Japanese font is needed to see them.

## Steps

1. Convert the file to XLSX
2. Look at the column "Japanese" and at the page header

- Expected: the cells contain 駅, 切符, 切符売り場, 病院, 水をください and 出口, the header is "Travel course 旅行". The reading is left out, because cells in XLSX have no ruby text
- Actual: four cells are empty. The other two contain only the text after the word, 売り場 and をください. In the header the reading is added to the word: "Travel course 旅行りょこう". The editor was not checked

## Versions

- Reproduced with 9.3.1-beta.1 (conversion to XLSX, texts compared in the file)
- Correct with the development build of 2026-12-27. The fix is on main and not in a 9.3 release

## How the file was made

Written by `scripts/bugs/core-418-ods-ruby-base-text-lost.py` (AI-assisted, Python standard library only, same bytes on every run). All names, addresses and data are made up.
