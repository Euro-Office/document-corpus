# Bold text in WMF pictures is drawn regular

Reported in https://github.com/Euro-Office/core/issues/732

Text in a WMF picture that uses a bold font is drawn with the regular font.

## Steps

1. The picture has "Regular text" (Arial, weight 400) and "Bold text" (Arial, weight 700)
2. Convert the file to PDF

- Expected: The second line is bold, as in LibreOffice
- Actual: Both lines are regular

## Versions

- Seen with 9.3.1-beta.1 and the development build of 2026-12-29 (file conversion, the editor was not checked)
- Not fixed yet

## How the file was made

Written from scratch by a script (AI-assisted), reduced to the bug. All names and data are made up.
