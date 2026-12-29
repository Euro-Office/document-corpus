#!/usr/bin/env python3
"""Egg count (XLSX): ten columns of the default width, they just fit on an A4 page."""
from office import save, target
from xlsx import CELL, HEAD, PAGE, TITLE, VIEW, line, put, sheet_data, style_part, workbook, xf

MONTHS = ['January', 'February', 'March', 'April', 'May', 'June', 'July', 'August', 'Sept', 'October', 'Nov', 'Dec']
put('A1', 'Egg count 2025', TITLE)
put('A2', 'Eggs per hen house and month')
line(4, ['Month', *(f'House {h}' for h in range(1, 9)), 'Total'], HEAD)
for r, month in enumerate(MONTHS, 5):
    eggs = [210 + 13 * h + (r * h * 29) % 89 for h in range(1, 9)]
    line(r, [month, *eggs], [CELL] + [6] * 8)
    put(f'J{r}', sum(eggs), 6, f'SUM(B{r}:I{r})')
# No column widths and no default width in the file: every column has the standard width of 8 characters
save(target('xlsx'), workbook('Egg count', {'Eggs': VIEW + sheet_data() + PAGE}, style_part('27506B', [xf(3, 0, 0, 1)])))
