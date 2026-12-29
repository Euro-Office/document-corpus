#!/usr/bin/env python3
"""Membership fees of a rowing club (XLSX): the first sheet holds the settings and is hidden."""
from office import save, target
from xlsx import CELL, HEAD, NUM, PAGE, SUM, TITLE, VIEW, cells, cols, line, put, sheet_data, style_part, workbook, xf

line(1, ('Group', 'Fee'), HEAD)
for r, row in enumerate((('Adult', 180), ('Student', 90), ('Family', 320)), 2):
    line(r, row, [CELL, NUM])
settings = VIEW + cols(16, 12) + sheet_data() + PAGE
cells.clear()
put('A1', 'Membership fees 2026', TITLE)
line(3, ('Member', 'Group', 'Fee', 'Paid on'), HEAD)
for r, row in enumerate((('Alice Example', 'Adult', 180, 46034), ('Bob Example', 'Student', 90, 46041), ('Carol Example', 'Family', 320, 46037), ('Dan Example', 'Adult', 180, 46055)), 4):
    line(r, row, [CELL, CELL, NUM, 6])
put('A8', 'Total', SUM)
put('B8', None, SUM)
put('C8', 770, SUM, 'SUM(C4:C7)')
put('D8', None, SUM)
files = workbook('Membership fees', {'Settings': settings, 'Fees': VIEW + cols(24, 14, 14, 14) + sheet_data() + PAGE}, style_part('27506B', [xf(14, 0, 0, 1)]))
files['xl/workbook.xml'] = files['xl/workbook.xml'].replace('<sheets>', '<bookViews><workbookView activeTab="1" firstSheet="1"/></bookViews><sheets>').replace('sheetId="1"', 'sheetId="1" state="hidden"')
save(target('xlsx'), files)
