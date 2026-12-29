#!/usr/bin/env python3
"""Results of a reading competition (XLSX): the place of guests whose points are not in the list of results."""
from office import save, target
from xlsx import CELL, HEAD, PAGE, TITLE, VIEW, cols, line, put, sheet_data, style_part, workbook

RESULTS = [('Alice', 88), ('Bob', 74), ('Carol', 91), ('Dan', 74), ('Erin', 67), ('Frank', 82), ('Grace', 79), ('Heidi', 58)]
GUESTS = [('Ivan', 82), ('Judy', 70), ('Mallory', 95)]
put('A1', 'Reading competition, Sampletown library', TITLE)
line(3, ('Class 6', 'Points', 'Place'), HEAD)
for r, (name, points) in enumerate(RESULTS, 4):
    line(r, (name, points), CELL)
    put(f'C{r}', None, CELL, f'RANK(B{r},$B$4:$B$11)')
put('A13', 'Guests from other schools. A place is only shown when the same number of points is in the list above.')
line(14, ('Guest', 'Points', 'RANK', 'RANK.EQ', 'RANK.AVG'), HEAD)
for r, (name, points) in enumerate(GUESTS, 15):
    line(r, (name, points), CELL)
    for col, function in zip('CDE', ('RANK', '_xlfn.RANK.EQ', '_xlfn.RANK.AVG')):
        put(f'{col}{r}', None, CELL, f'{function}(B{r},$B$4:$B$11)')
save(target('xlsx'), workbook('Reading competition', {'Results': VIEW + cols(24, 12, 12, 12, 12) + sheet_data() + PAGE}, style_part('5B2A6E')))
