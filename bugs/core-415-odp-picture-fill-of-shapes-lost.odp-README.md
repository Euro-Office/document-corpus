# Shapes filled with a picture are empty (ODP)

Fixed in https://github.com/Euro-Office/core/pull/415

One slide with four flooring samples. Each sample is a square filled with a stretched picture. The size given for the picture is 0 for the first three squares and 2 cm for "Terracotta tiles". A stretched picture ignores this size.

## Steps

1. Convert the file to PPTX or PDF, or open it in the presentation editor

- Expected: the pictures fill all four squares
- Actual: the first three squares are empty, the terracotta picture is a small square in the middle. The editor was not checked

## Versions

- Reproduced with 9.3.1-beta.1 (conversion to PPTX and PDF)
- Correct with the development build of 2026-12-27. The fix is on main and not in a 9.3 release

## How the file was made

Written by `scripts/bugs/core-415-odp-picture-fill-of-shapes-lost.py` (AI-assisted, Python standard library only, same bytes on every run). All names, addresses and data are made up.
