# Scientific number format with a unit becomes a plain decimal in ODS

Reported in https://github.com/Euro-Office/core/issues/710

Cells with a scientific format and a text behind it, such as `0.00E+00" mol"`, are saved to ODS as a normal number with four decimals. Small values lose their digits on screen.

## Steps

1. A1 has 0.00185 with the format `0.00E+00" mol"`, A2 the same with `0.00E+00\ "V"`, A3 with the built-in format `0.00E+00`
2. Convert the file to ODS
3. Open the ODS file in LibreOffice

- Expected: 1.85E-03 mol, 1.85E-03 V and 1.85E-03
- Actual: 0.0019  mol (with two spaces), 0.0019 V and 1.8500E-3. The last one is still scientific, but has four decimals and one exponent digit

## Versions

- Seen with 9.3.1-beta.1 and the development build of 2026-12-29 (file conversion, the editor was not checked)
- Not fixed yet

## How the file was made

Written from scratch by a script (AI-assisted), reduced to the bug. All names and data are made up.
