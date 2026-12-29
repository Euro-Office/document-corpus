#!/usr/bin/env python3
"""Key register (XLSX): a formula counts the lines with a key number that is entered twice. Four rooms have no key number yet."""
from office import save, target
from xlsx import CELL, HEAD, PAGE, SUM, TITLE, VIEW, cols, line, put, sheet_data, style_part, workbook, xf

ROOMS = [('Kitchen', 104), ('Workshop', 107), ('Archive', None), ('Boiler room', 111), ('Hall', 107), ('Attic', None), ('Office', 102), ('Garage', None), ('Shed', 115), ('Cellar', None)]
put('A1', 'Key register', TITLE)
put('A2', 'Community centre Sampletown, 2 March 2026')
line(4, ['Room', 'Key number'], HEAD)
for n, room in enumerate(ROOMS, 5):
    line(n, room, CELL)
last = 4 + len(ROOMS)
keys = f'B5:B{last}'
put(f'A{last + 2}', 'Lines with a key number that is entered twice', SUM)
# No stored result, so every program calculates it on opening
put(f'B{last + 2}', None, 6, f'SUMPRODUCT(--(COUNTIF({keys},{keys})>1))')
put(f'A{last + 3}', 'The result should be 2: workshop and hall share the number 107.')
save(target('xlsx'), workbook('Key register', {'Keys': VIEW + cols(46, 14) + sheet_data() + PAGE}, style_part('5D4A1F', [xf(0, 3, 3, 1)])))
