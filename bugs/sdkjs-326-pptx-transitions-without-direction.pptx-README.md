# Slide transitions without a direction play in a wrong one (PPTX)

Fixed in https://github.com/Euro-Office/sdkjs/pull/326

A slide show for a garden open day. Slides 2 to 5 have the transitions push, wipe, strips and split. The file names no direction for them, so the default of the file format counts.

## Steps

1. Open the file in the presentation editor
2. Start the slide show and go through the slides

- Expected: push and wipe come from the right, strips come from the lower right corner, split opens horizontally outwards
- Actual: push is set to come from the bottom, strips from the upper right corner, split opens vertically. Wipe is right. This was read from the settings the program has after opening the file, the slide show itself was not watched

## Versions

- Reproduced with 9.3.1-beta.1 (settings read with Document Builder)
- Correct with the development build of 2026-12-27. The fix is on main and not in a 9.3 release

## How the file was made

Written by `scripts/bugs/sdkjs-326-pptx-transitions-without-direction.py` (AI-assisted, Python standard library only, same bytes on every run). All names, addresses and data are made up.
