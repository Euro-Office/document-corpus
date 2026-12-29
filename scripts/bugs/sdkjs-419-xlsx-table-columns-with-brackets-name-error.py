#!/usr/bin/env python3
"""Electricity readings of a sports hall (XLSX): a table whose column names contain units in square brackets."""
from office import S, XML, rels, save, target
from xlsx import CELL, HEAD, NUM, PAGE, SUM, TITLE, VIEW, cols, line, put, sheet_data, style_part, workbook, xf

READINGS = [('January', 4120), ('February', 3865), ('March', 3410), ('April', 2690), ('May', 2115), ('June', 1870), ('July', 1240), ('August', 1385)]
PRICE = 0.31
COLUMNS = ['Month', 'Use [kWh]', 'Cost [EUR]']
put('A1', 'Electricity, sports hall Sampletown 2025', TITLE)
line(3, COLUMNS, HEAD)
for r, (month, use) in enumerate(READINGS, 4):
    line(r, (month, use, use * PRICE), [CELL, 6, NUM])
last = 3 + len(READINGS)
# No stored results, so that every program has to calculate. An apostrophe marks the brackets that belong to the name
for r, (label, formula, style) in enumerate((('Total use, kWh', "SUM(Readings[Use '[kWh']])", 7), ('Total cost, EUR', "SUM(Readings[Cost '[EUR']])", SUM),
                                             ('Highest use in a month, kWh', "MAX(Readings[Use '[kWh']])", 7), ('Months in the table', 'COUNTA(Readings[Month])', 7)), last + 2):
    put(f'A{r}', label, SUM)
    put(f'B{r}', None, SUM)
    put(f'C{r}', None, style, formula)
table = XML + (f'<table xmlns="{S}" id="1" name="Readings" displayName="Readings" ref="A3:C{last}" totalsRowShown="0"><autoFilter ref="A3:C{last}"/><tableColumns count="3">'
               + ''.join(f'<tableColumn id="{i}" name="{c}"/>' for i, c in enumerate(COLUMNS, 1)) + '</tableColumns></table>')
sheet = VIEW + cols(30, 16, 16) + sheet_data() + PAGE + '<tableParts count="1"><tablePart r:id="rId1"/></tableParts>'
save(target('xlsx'), workbook('Electricity readings', {'Readings': sheet}, style_part('7A4B12', [xf(3, 0, 0, 1), xf(3, 3, 3, 1)]),
                              {'xl/tables/table1.xml': 'officedocument.spreadsheetml.table+xml'},
                              {'xl/tables/table1.xml': table, 'xl/worksheets/_rels/sheet1.xml.rels': rels(('rId1', 'table', '../tables/table1.xml'))}))
