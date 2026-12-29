# Rotated shapes gain a full turn on every save (ODP)

Fixed in https://github.com/Euro-Office/core/pull/355

Poster of a flea market with three tilted labels: -12, 8 and -6 degrees. The slide looks right, the problem is in the stored angle.

## Steps

1. Convert the file to PPTX, and the PPTX back to ODP
2. Repeat this a few times and look at the angle of the labels in the PPTX file (attribute `rot`, 60000 is one degree)

- Expected: 348, 8 and 354 degrees in every round
- Actual: "Table: 8 euros" has 368 degrees in the first PPTX. All three angles grow by 360 degrees per round: 708, 728 and 714 in the second, 1068, 1088 and 1074 in the third. The editor was not checked

## Versions

- Reproduced with 9.3.1-beta.1 (conversion to PPTX and back to ODP, three rounds)
- Correct with the development build of 2026-12-27. The fix is on main and not in a 9.3 release

## How the file was made

Written by `scripts/bugs/core-355-odp-rotation-gains-a-turn.py` (AI-assisted, Python standard library only, same bytes on every run). All names, addresses and data are made up.
