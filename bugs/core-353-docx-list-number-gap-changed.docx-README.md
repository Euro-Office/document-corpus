# Wide gap after list numbers that are followed by a space or nothing (DOCX to ODT)

Fixed in https://github.com/Euro-Office/core/pull/353

A quiz sheet. The numbers "Question 1:" and "[a]" are followed by a space, the arrows of the instructions by nothing. In Word this is the list option "Follow number with".

## Steps

1. Convert the file to ODT, or open it in the editor and save it as ODT
2. Look at the space between the numbers or arrows and the text

- Expected: one space after "Question 1:" and "[a]", no space after the arrows
- Actual: the text jumps to the next tab stop after every number and arrow

## Versions

- Reproduced with 9.3.1-beta.1 (conversion to ODT, result checked in LibreOffice)
- Correct with the development build of 2026-12-27. The fix is on main and not in a 9.3 release

## How the file was made

Written by `scripts/bugs/core-353-docx-list-number-gap-changed.py` (AI-assisted, Python standard library only, same bytes on every run). All names, addresses and data are made up.
