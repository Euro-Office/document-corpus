# Tiling pattern with the blend mode Multiply is painted opaque

Reported in https://github.com/Euro-Office/core/issues/729

A shape filled with a tiling pattern covers what is behind it, although the PDF file asks for Multiply. Text and lines below highlighted areas disappear.

## Steps

1. The page has a blue bar and two yellow boxes with Multiply over it. The left box has a plain fill, the right one a pattern
2. Convert the file to PNG

- Expected: The bar is green where it crosses either box (Poppler shows this)
- Actual: The left box is right, the right box hides the bar

## Versions

- Seen with 9.3.1-beta.1 and the development build of 2026-12-29 (file conversion, the editor was not checked)
- Not fixed yet

## How the file was made

Written from scratch by a script (AI-assisted), reduced to the bug. All names and data are made up.
