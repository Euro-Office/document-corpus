#!/usr/bin/env python3
"""Attendance list (XLSX): bordered cells to tick by hand, and bordered empty lines for late registrations."""
from office import save, target
from xlsx import CELL, HEAD, PAGE, TITLE, VIEW, cols, line, put, sheet_data, style_part, workbook

NAMES = ['Alice Example', 'Bob Sample', 'Carla Placeholder', 'Deniz Example', 'Emil Sample', 'Fatma Placeholder', 'Greta Example', 'Hugo Sample', 'Ines Placeholder', 'Jan Example']
put('A1', 'Attendance: first aid course', TITLE)
put('A2', 'Room 4, Sampletown community centre. Please tick on arrival.')
line(4, ['Name', '4 March', '11 March', '18 March', '25 March', '1 April', '8 April'], HEAD)
for r, name in enumerate(NAMES, 5):
    line(r, [name] + [None] * 6, CELL)
# Empty lines for people who register late: no value in any cell, only borders
for r in range(15, 21):
    line(r, [None] * 7, CELL)
put('A22', 'Course leader: ____________________')
sheet = VIEW + cols(24, 10, 10, 10, 10, 10, 10) + sheet_data() + PAGE
save(target('xlsx'), workbook('Attendance list', {'Attendance': sheet}, style_part('1E6B52')))
