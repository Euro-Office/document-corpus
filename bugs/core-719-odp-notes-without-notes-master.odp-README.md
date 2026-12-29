# PPTX made from an ODP file with notes has no notes master

Reported in https://github.com/Euro-Office/core/issues/719

When a slide has speaker notes, the PPTX file gets a notes slide but no notes master. The PPTX format requires a notes slide to refer to a notes master.

## Steps

1. The slide has the note "Speak slowly"
2. Convert the file to PPTX
3. List the parts of the PPTX file

- Expected: `ppt/notesMasters/notesMaster1.xml` exists, and the notes slide and the presentation refer to it
- Actual: Only `ppt/notesSlides/notesSlide1.xml` exists, its only link is the slide. Not checked in PowerPoint

## Versions

- Seen with 9.3.1-beta.1 and the development build of 2026-12-29 (file conversion, the editor was not checked)
- Not fixed yet

## How the file was made

Written from scratch by a script (AI-assisted), reduced to the bug. All names and data are made up.
