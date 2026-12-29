#!/usr/bin/env python3
"""Phone duty (XLSX): one narrow column per hour, the table just fits on an A4 page."""
from office import save, target
from xlsx import CELL, HEAD, PAGE, TITLE, VIEW, cols, line, put, sheet_data, style_part, workbook, xf

DUTY = {'Alice Example': (7, 11), 'Bob Sample': (9, 13), 'Carla Placeholder': (11, 15), 'Deniz Example': (13, 17), 'Emil Sample': (15, 19), 'Fatma Placeholder': (17, 21)}
put('A1', 'Phone duty on weekdays', TITLE)
put('A2', 'x = on duty in this hour. Swaps: duty@example.org')
line(4, ['Name', *range(7, 21)], HEAD)
for r, (name, (start, end)) in enumerate(DUTY.items(), 5):
    line(r, [name] + ['x' if start <= h < end else '-' for h in range(7, 21)], [CELL] + [6] * 14)
sheet = VIEW + cols(18, *[5] * 14) + sheet_data() + PAGE
save(target('xlsx'), workbook('Phone duty', {'Phone duty': sheet}, style_part('5A2E7A', [xf(0, 0, 0, 1, '<alignment horizontal="center"/>')])))
