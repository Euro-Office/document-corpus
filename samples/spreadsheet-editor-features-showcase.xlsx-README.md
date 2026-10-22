# Spreadsheet Editor features showcase

One workbook that brings together, visually, most of what the Euro-Office Spreadsheet Editor can display, one feature family
per tab. Use it for rendering and theming work, zoom and print checks, import/export round trips, regression checks and demos.
Not meant for heavy performance or large-data tests: each tab holds at most a few dozen rows of data.

## Contents

- `Welcome`: the tab the file opens on.
- `Overview`: a one-screen summary, grid content on the left, drawing objects on the right.
- Colors and color encodings: theme colors and tints, standard colors, a hue and lightness grid, and the same color stored as
  automatic, RGB, theme and indexed (switch Layout > Colors to see which cells follow the color theme).
- Grid: structure (borders, merged cells, comments, hyperlinks, frozen panes, groups), filters, cell and table styles,
  pattern and gradient fills, rich text, number formats.
- Conditional formatting: color scales, data bars and icon sets, with their rule options.
- Views: right-to-left, formulas, no gridlines or headings, hidden and very hidden sheets.
- Objects: charts, slicers, SmartArt, shapes, text art, equations, checkboxes, ink, sparklines, a pivot table, pictures.

## How it was made

Generated with an AI-assisted script (openpyxl) for everything a file library can write, then opened in the Euro-Office editor,
where a browser script added the rest through the Spreadsheet Editor API (shapes, text art, equations, SmartArt, sparklines, slicers, a pivot
table, ink). Refined by hand afterwards. The tile textures are drawn by a script
(noise and pattern functions, no image input).

## Pictures

CC0 or public domain photos from Wikimedia Commons, cropped to fit. None needs attribution; the sources are listed for reference.

| Picture | Source | Author | License |
|---|---|---|---|
| Colored pencils | [Colored pencils lined up on pink surface](https://commons.wikimedia.org/wiki/File:Colored_pencils_lined_up_on_pink_surface.jpg) | Artsy Crafty | CC0 |
| Aurora | [Aurora borealis over Eielson Air Force Base, Alaska](https://commons.wikimedia.org/wiki/File:Aurora_borealis_over_Eielson_Air_Force_Base,_Alaska.jpg) | Joshua Strang, US Air Force | Public domain |
| Butterfly | [Gulf Fritillary butterfly on a peach colored zinnia](https://commons.wikimedia.org/wiki/File:Sunday_Walk_around_the_abbey_-_the_Gulf_Fritillary_butterfly_on_a_peach_colored_Zennia.jpg) | abbeyprivate | CC0 |
| Siamese cat | [Blue eyes](https://commons.wikimedia.org/wiki/File:Blue_eyes_(35919345532).jpg) | svklimkin | CC0 |
| Arctic fox | [Vulpes lagopus in Iceland](https://commons.wikimedia.org/wiki/File:Vulpes_lagopus_in_Iceland.jpg) | Jonatan Pie | CC0 |

## Known limits

- The stock chart renders empty.
- Line sparkline options (high, low, first, last, negative, axis) are stored but not drawn.
- The tab named `Very hidden sheet` is stored as plain hidden: the editor does not keep the very hidden state when it saves.
- Saving the file from the editor rewrites the indexed colors of the color encodings tab as system colors, so those cells
  no longer match their labels. Edit a copy if the encodings matter for your test.
