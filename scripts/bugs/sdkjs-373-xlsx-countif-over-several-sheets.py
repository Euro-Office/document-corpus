#!/usr/bin/env python3
"""Late deliveries of three months (XLSX): the summary counts over a range that runs through all three sheets."""
from office import save, target
from xlsx import CELL, HEAD, PAGE, SUM, TITLE, VIEW, cells, cols, line, put, sheet_data, style_part, workbook, xf

MONTHS = {'January': 'on time,late,on time,on time,late,on time', 'February': 'on time,on time,on time,late,on time,on time', 'March': 'late,late,on time,on time,on time,late'}
SUPPLIERS = ['North Mill', 'Hill Dairy', 'Lake Bakery', 'River Farm', 'Old Orchard', 'East Press']
sheets = {}
put('A1', 'Late deliveries, first quarter 2026', TITLE)
line(3, ('Month', 'Late'), HEAD)
for r, month in enumerate(MONTHS, 4):
    put(f'A{r}', month, CELL)
    put(f'B{r}', None, CELL, f'COUNTIF({month}!B4:B9,"late")')
put('A7', 'All months, added up', SUM)
put('B7', None, 6, 'SUM(B4:B6)')
put('A8', 'All months, one formula', SUM)
put('B8', None, 6, 'COUNTIF(January:March!B4:B9,"late")')
sheets['Summary'] = VIEW + cols(28, 14) + sheet_data() + PAGE
for month, states in MONTHS.items():
    cells.clear()
    put('A1', f'Deliveries in {month}', TITLE)
    line(3, ('Supplier', 'Delivery'), HEAD)
    for r, pair in enumerate(zip(SUPPLIERS, states.split(',')), 4):
        line(r, pair, CELL)
    sheets[month] = VIEW + cols(28, 14) + sheet_data() + PAGE
save(target('xlsx'), workbook('Late deliveries', sheets, style_part('8A2B2B', [xf(0, 3, 3, 1)])))
