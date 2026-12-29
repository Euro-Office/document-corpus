# List bullets are counted as words

Fixed in https://github.com/Euro-Office/sdkjs/pull/212, reported in https://github.com/Euro-Office/DocumentServer/issues/540

A packing list for a camp with 16 items in bulleted lists. The text has 78 words.

## Steps

1. Open the file in the document editor
2. Look at the word count in the status bar

- Expected: 78 words, bullets do not count
- Actual: 94 words, every bullet counts as one word

## Versions

- Reproduced with 9.3.1-beta.1 (statistics of the document read with a Document Builder script, the status bar of the editor was not checked)
- First fixed in 9.3.9, checked with the development build of 2026-12-27

## How the file was made

Written by `scripts/bugs/sdkjs-212-docx-bullets-counted-as-words.py` (AI-assisted, Python standard library only, same bytes on every run). All names, addresses and data are made up.
