#!/usr/bin/env python3
"""Shift plan of a cafe (XLSX): a conditional format colours the centred entries, which are swaps still to be confirmed."""
from office import save, target
from xlsx import CELL, HEAD, PAGE, TITLE, VIEW, cols, line, put, sheet_data, style_part, workbook, xf

DAYS = ('Monday', 'Tuesday', 'Wednesday', 'Thursday', 'Friday')
SHIFTS = {'07:00 to 11:00': 'Alice,Bob,Alice,*Carol,Bob', '11:00 to 15:00': 'Carol,Dan,*Erin,Dan,Carol', '15:00 to 19:00': 'Erin,*Alice,Bob,Erin,*Dan'}
put('A1', 'Shift plan, week 12', TITLE)
put('A2', 'Centred entries are swaps that still have to be confirmed. They get a yellow background.')
line(4, ('Shift',) + DAYS, HEAD)
for r, (shift, names) in enumerate(SHIFTS.items(), 5):
    put(f'A{r}', shift, CELL)
    for col, name in zip('BCDEF', names.split(',')):
        put(f'{col}{r}', name.strip('*'), 6 if name[0] == '*' else CELL)
rule = '<conditionalFormatting sqref="B5:F7"><cfRule type="expression" dxfId="0" priority="1"><formula>CELL("prefix",B5)="^"</formula></cfRule></conditionalFormatting>'
styles = style_part('27506B', [xf(0, 0, 0, 1, '<alignment horizontal="center"/>')]).replace(
    '</styleSheet>', '<dxfs count="1"><dxf><fill><patternFill patternType="solid"><bgColor rgb="FFFFE27A"/></patternFill></fill></dxf></dxfs></styleSheet>')
save(target('xlsx'), workbook('Shift plan', {'Week 12': VIEW + cols(18, 13, 13, 13, 13, 13) + sheet_data() + rule + PAGE}, styles))
