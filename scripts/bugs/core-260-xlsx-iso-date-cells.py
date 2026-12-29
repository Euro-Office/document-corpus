#!/usr/bin/env python3
"""Loans of tools (XLSX): the dates are stored as ISO 8601 dates, not as serial numbers."""
from office import save, target
from xlsx import CELL, HEAD, PAGE, TITLE, VIEW, cells, cols, line, put, sheet_data, style_part, workbook, xf

LOANS = [('Cordless drill', 'Alice Example', '2026-01-05', '2026-01-09'), ('Tile cutter', 'Bob Sample', '2026-01-07', '2026-01-08'), ('Hedge trimmer', 'Carla Placeholder', '2026-01-10', '2026-01-12'),
         ('Paint sprayer', 'Deniz Example', '2026-01-12', '2026-01-16'), ('Step ladder', 'Emil Sample', '2026-01-13', '2026-01-14'), ('Floor sander', 'Fatma Placeholder', '2026-01-17', '2026-01-19')]
put('A1', 'Tool library: loans in January', TITLE)
put('A2', 'Please return tools by 18:00 on the last day.')
line(4, ['Tool', 'Borrowed by', 'From', 'To'], HEAD)
for r, (tool, person, start, end) in enumerate(LOANS, 5):
    line(r, [tool, person], CELL)
    for col, day in (('C', start), ('D', end)):
        cells[f'{col}{r}'] = f'<c r="{col}{r}" s="6" t="d"><v>{day}</v></c>'
formats = '<numFmts count="1"><numFmt numFmtId="164" formatCode="d\\ mmm\\ yyyy"/></numFmts>'
sheet = VIEW + cols(22, 24, 15, 15) + sheet_data() + PAGE
save(target('xlsx'), workbook('Tool loans', {'Loans': sheet}, style_part('7A3E12', [xf(164, 0, 0, 1)], formats)))
