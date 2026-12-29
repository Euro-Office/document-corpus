#!/usr/bin/env python3
"""Equipment register on two pages (XLSX): the list is a table (structured range), no rows are set to repeat."""
from office import S, XML, rels, save, target
from xlsx import CELL, HEAD, PAGE, TITLE, VIEW, cols, line, put, sheet_data, style_part, workbook, xf

KINDS = [('Cordless drill', 'Workshop'), ('Projector', 'Meeting room'), ('Step ladder', 'Store'), ('Notebook', 'Office'), ('Extension lead', 'Store'), ('Label printer', 'Office'), ('Vacuum cleaner', 'Cellar')]
put('A1', 'Equipment register', TITLE)
put('A2', 'Status: January 2026')
HEADS = ['Number', 'Item', 'Place', 'Bought']
line(4, HEADS, HEAD)
LAST = 80
for r in range(5, LAST + 1):
    n = r - 4
    kind, place = KINDS[n * 5 % 7]
    line(r, [1000 + n, f'{kind} {1 + n // 7}', place, 2015 + n * 3 % 11], [6, CELL, CELL, 6])
sheet = VIEW + cols(10, 34, 20, 10) + sheet_data() + PAGE + '<tableParts count="1"><tablePart r:id="rId1"/></tableParts>'
table = XML + (f'<table xmlns="{S}" id="1" name="Equipment" displayName="Equipment" ref="A4:D{LAST}" totalsRowShown="0"><autoFilter ref="A4:D{LAST}"/><tableColumns count="4">'
               + ''.join(f'<tableColumn id="{i}" name="{h}"/>' for i, h in enumerate(HEADS, 1)) + '</tableColumns></table>')
save(target('xlsx'), workbook('Equipment register', {'Equipment': sheet}, style_part('7A3E12', [xf(1, 0, 0, 1)]), {'xl/tables/table1.xml': 'officedocument.spreadsheetml.table+xml'}, {
    'xl/tables/table1.xml': table, 'xl/worksheets/_rels/sheet1.xml.rels': rels(('rId1', 'table', '../tables/table1.xml'))}))
