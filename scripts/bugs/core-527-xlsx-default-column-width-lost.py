#!/usr/bin/env python3
"""Kitchen rota (XLSX): the default column width of the sheet is 15.7 characters, the base width next to it is 10. No column has a width of its own."""
from office import save, target
from xlsx import CELL, HEAD, MARGINS, TITLE, VIEW, line, put, sheet_data, style_part, workbook

DAYS = ['Monday', 'Tuesday', 'Wednesday', 'Thursday', 'Friday']
TASKS = {'Breakfast': ['Alice Example', 'Bob Example', 'Alice Example', 'Carol Example', 'Bob Example'], 'Lunch': ['Dan Example', 'Carol Example', 'Bob Example', 'Alice Example', 'Dan Example'],
         'Dinner': ['Carol Example', 'Dan Example', 'Carol Example', 'Bob Example', 'Alice Example'], 'Washing up': ['Bob Example', 'Alice Example', 'Dan Example', 'Dan Example', 'Carol Example'],
         'Shopping': ['Frank Example', 'nobody', 'Frank Example', 'nobody', 'Frank Example']}
put('A1', 'Kitchen rota, week 12', TITLE)
put('A2', 'Sampletown youth hostel, 16 to 20 March 2026')
line(4, ['Task', *DAYS], HEAD)
for n, (task, names) in enumerate(TASKS.items(), 5):
    line(n, [task, *names], CELL)
put('A11', 'Please swap shifts among yourselves and tell the office: office@example.org')
view = VIEW.replace('<sheetFormatPr', '<sheetFormatPr baseColWidth="10" defaultColWidth="15.7109375"').replace('defaultRowHeight="15"', 'defaultRowHeight="14.4"')
page = MARGINS + '<pageSetup paperSize="9" orientation="landscape"/>'
save(target('xlsx'), workbook('Kitchen rota', {'Rota': view + sheet_data() + page}, style_part('7A3E1D')))
