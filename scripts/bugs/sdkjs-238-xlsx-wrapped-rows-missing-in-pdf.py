#!/usr/bin/env python3
"""Inspection list of playgrounds (XLSX) with long wrapped remarks: the rows have no stored height, it follows from the text."""
from office import save, target
from xlsx import HEAD, PAGE, TITLE, VIEW, cols, line, put, sheet_data, style_part, workbook, xf

PLACES = ['Mill Lane', 'Station Square', 'Oak Park', 'River Meadow', 'School Hill', 'Market Street', 'Harbour Green', 'Church Road', 'Lake Side', 'North Gate',
          'South Gate', 'Hill Top', 'Garden Street', 'Park Avenue', 'Old Mill', 'West End', 'Canal Bridge', 'Forest Edge', 'Sports Ground', 'Village Hall']
ITEMS = [('Swing', 'The chains are worn at the upper hooks. Replace both chains before the season starts and check the hooks again after four weeks.', 'Repair'),
         ('Slide', 'No faults found. The sand at the end of the slide has to be filled up by about ten centimetres.', 'Refill sand'),
         ('Climbing frame', 'Two bolts on the north side were loose and have been tightened. One rung shows a crack along the grain, it is closed off with tape until the new rung arrives.', 'Closed'),
         ('Bench', 'One slat is broken.', 'Repair')]
put('A1', 'Playground inspection, spring 2026', TITLE)
line(3, ['No.', 'Playground', 'Equipment', 'Remarks', 'Result'], HEAD)
for n in range(80):
    item, remark, result = ITEMS[(n + n // 4) % 4]
    line(n + 4, [n + 1, PLACES[n // 4], item, remark, result], 6)
put('A85', 'Inspected by Alice Example. Questions: playgrounds@example.org')
sheet = VIEW + cols(6, 17, 16, 34, 13) + sheet_data() + PAGE
save(target('xlsx'), workbook('Playground inspection', {'Inspection': sheet}, style_part('2E6B4F', [xf(0, 0, 0, 1, '<alignment vertical="top" wrapText="1"/>')])))
