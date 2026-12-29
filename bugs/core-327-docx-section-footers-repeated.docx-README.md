# Saving as ODT repeats the footers of all earlier sections

Fixed in https://github.com/Euro-Office/core/pull/327

Booking sheets for five rooms. Each room is a section with a footer of its own, and the footers use colours, bold and italic text. The converted document looks right, only the file has too much in it. In a small file like this one it does no harm. In documents with many sections it made saving slow and the file large.

## Steps

1. Convert the file to ODT, or open it in the editor and save it as ODT
2. Unpack the ODT and count the automatic text styles (T1, T2 and so on) in `styles.xml`, and how many of them are used

- Expected: 18 text styles, all of them used
- Actual: 48 text styles, 30 of them are not used anywhere. They come from extra copies of the footers

## Versions

- Reproduced with 9.3.1-beta.1 (conversion to ODT, checked in the content of the ODT file)
- Correct with the development build of 2026-12-27. The fix is on main and not in a 9.3 release

## How the file was made

Written by `scripts/bugs/core-327-docx-section-footers-repeated.py` (AI-assisted, Python standard library only, same bytes on every run). All names, addresses and data are made up.
