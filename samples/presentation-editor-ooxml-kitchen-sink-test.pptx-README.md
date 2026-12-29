# OOXML kitchen-sink test: Presentation Editor

One PPTX that packs in as many PresentationML and DrawingML features as fit, one feature group per chapter: 23 chapters on
62 slides (one hidden), 695 different XML elements. Counterpart to `presentation-editor-odf-kitchen-sink-test.odp`.

## Contents

0 title and linked chapter list, 1 masters and backgrounds, 2 layouts and placeholders, 3 characters, 4 paragraphs,
5 bullets and numbering (all 41 number types), 6 text boxes and WordArt (all 40 warps), 7 right-to-left, East Asian and other
scripts, 8 tables, 9 charts (13, each with an embedded workbook; the 13th is in chapter 19), 10 SmartArt, 11 pictures,
12 shapes (178 presets, adjust values, custom geometry), 13 fills and lines (all 54 patterns), 14 effects and 3D,
15 connectors and groups, 16 equations, 17 links and actions, 18 transitions (52 kinds, spread over slides 1 to 53),
19 animations, 20 sound, 21 fields, speaker notes, notes master and handout master, 22 comments, 23 embedded workbook,
alternative text, locks, tags, a hidden slide, custom shows and show settings.

The small grey line on every slide names the features it covers and its transition.

## How to use it

Open it in Euro-Office and in PowerPoint side by side and compare slide by slide. Start the slide show to check transitions,
animations, sounds and click actions. Also useful for open/save round trips (PPTX -> editor -> PPTX, PPTX -> ODP). It is not
meant for performance tests.

## How it was made

`scripts/generate-pptx.py` (AI-assisted, Python standard library only) writes every XML part itself, from ECMA-376 and the Microsoft
Open Specifications. No template or library was used. Two runs give the same bytes. All text, pictures and sounds are
generated, names and addresses are made up. No fonts are embedded.

`scripts/check-pptx.py FILE SCHEMA_DIR WORK_DIR` checks the package, the ids and the ECMA-376 5th edition transitional schemas.

## Known limits

- It opens in PowerPoint without a repair prompt (2026-12-29). The slides have not been compared one by one
- Not checked against a schema: the SmartArt drawing part, content in Microsoft extension namespaces, SVG, the core properties
- `buSzPct` is written as `150000`, as Office does; the published schema only allows `150%`
- The SmartArt data has no presentation points, an application has to lay it out again when it is edited
- Date fields show the current date, so renderings differ from day to day
- Not included: modern comments, video, ink, 3D models, slide zoom, newer chart types (waterfall, treemap and similar),
  filled radar and surface charts, legacy VML, linked pictures, macros
