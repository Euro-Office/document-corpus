#!/usr/bin/env python3
"""Guest feedback of a campsite (XLSX) with emoji in some comments, meant to be saved as CSV."""
from office import save, target
from xlsx import CELL, HEAD, PAGE, TITLE, VIEW, cols, line, put, sheet_data, style_part, workbook

ITEMS = [('2026-07-02', 'Alice', 'Tent', 5, 'Great place, we come back \U0001F600'), ('2026-07-03', 'Bob', 'Caravan', 4, 'Quiet at night, good showers'),
         ('2026-07-05', 'Carol', 'Tent', 5, 'The children loved the lake \U0001F3CA\U0001F31E'), ('2026-07-08', 'Dan', 'Cabin', 3, 'The cabin was cold in the morning'),
         ('2026-07-09', 'Erin', 'Caravan', 2, 'Too much rain \U0001F327 but friendly staff'), ('2026-07-12', 'Frank', 'Tent', 4, 'Fresh bread every day \U0001F956'),
         ('2026-07-15', 'Grace', 'Cabin', 5, 'Beautiful walks, café on site')]

put('A1', 'Guest feedback, July 2026', TITLE)
put('A2', 'Campsite Sampletown. Stars from 1 (poor) to 5 (very good).')
line(4, ('Date', 'Guest', 'Stay', 'Stars', 'Comment'), HEAD)
for row, item in enumerate(ITEMS, 5):
    line(row, item, CELL)
sheet = VIEW + cols(12, 12, 12, 8, 40) + sheet_data() + PAGE
save(target('xlsx'), workbook('Guest feedback', {'Feedback': sheet}, style_part('1F5C3A')))
