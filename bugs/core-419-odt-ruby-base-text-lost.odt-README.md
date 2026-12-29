# Words with ruby text disappear from an ODT

Fixed in https://github.com/Euro-Office/core/pull/419

A phrase sheet for a trip to Japan. The Japanese words are written in Latin letters, with the pronunciation as ruby text (small text above the word).

## Steps

1. Open the file in the editor, or convert it to DOCX or PDF
2. Look at the left column of the table and the sentences below it

- Expected: all words are there, for example "Sumimasen, Ueno-eki wa doko desu ka?". The small text above the words is not supported and is left out
- Actual: the words disappear together with the small text. The left column is empty except for "or", and the sentence reads ",  wa  desu ka?"

## Versions

- Reproduced with 9.3.1-beta.1 (conversion to PDF)
- Correct with the development build of 2026-12-27. The fix is on main and not in a 9.3 release

## How the file was made

Written by `scripts/bugs/core-419-odt-ruby-base-text-lost.py` (AI-assisted, Python standard library only, same bytes on every run). All names, addresses and data are made up.
