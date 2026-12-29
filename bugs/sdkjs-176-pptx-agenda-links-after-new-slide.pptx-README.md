# Links to slides open the wrong slide after a slide is inserted

Fixed in https://github.com/Euro-Office/sdkjs/pull/176

An induction deck with six slides. Each entry on the agenda (slide 2) links to its slide.

## Steps

1. Open the file in the presentation editor
2. Select slide 3, "Before you start", in the slide list and press Enter to add a slide after it
3. Go back to slide 2 and Ctrl+click "Your first shift"
4. Save the file, open it again and repeat step 3

- Expected: the link opens "Your first shift", which is slide 5 now
- Actual: the link opens the new, empty slide 4. "Guiding visitors" and "In an emergency" are one slide off as well, also in the saved file

## Versions

- Reproduced with 9.3.10 (editor in Chromium)
- Correct with the development build of 2026-12-27. The fix is on main and not in a 9.3 release

## How the file was made

Written by `scripts/bugs/sdkjs-176-pptx-agenda-links-after-new-slide.py` (AI-assisted, Python standard library only, same bytes on every run). All names, addresses and data are made up.
