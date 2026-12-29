#!/usr/bin/env python3
"""Room bookings (XLSX): the head row is coloured over the whole width of the sheet."""
from office import save, target
from xlsx import CELL, HEAD, PAGE, TITLE, VIEW, cols, line, put, sheet_data, style_part, workbook

BOOKINGS = [('Monday', '09:00', 'Yoga', 'Hall'), ('Monday', '18:30', 'Choir', 'Hall'), ('Tuesday', '10:00', 'Language cafe', 'Room 2'), ('Wednesday', '16:00', 'Homework club', 'Room 1'),
            ('Thursday', '19:00', 'Chess', 'Room 2'), ('Friday', '15:00', 'Repair cafe', 'Workshop'), ('Saturday', '11:00', 'Flea market', 'Yard')]
put('A1', 'Weekly room bookings', TITLE)
line(3, ['Day', 'Start', 'Group', 'Room'], HEAD)
for r, booking in enumerate(BOOKINGS, 4):
    line(r, booking, CELL)
put('A12', 'Bookings: rooms@example.org')
# Row 3 has a row format, so it is coloured up to the last column, XFD. All 16384 columns are declared
widths = cols(14, 10, 24, 16).replace('</cols>', '<col min="5" max="16384" width="10" customWidth="1"/></cols>')
sheet = VIEW + widths + sheet_data({3: f' s="{HEAD}" customFormat="1"'}) + PAGE
save(target('xlsx'), workbook('Room bookings', {'Bookings': sheet}, style_part('27506B')))
