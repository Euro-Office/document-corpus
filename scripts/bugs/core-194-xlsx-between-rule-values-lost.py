#!/usr/bin/env python3
"""Temperature log of a cold store (XLSX): a "between" rule colours the readings in the allowed range."""
from office import save, target
from xlsx import CELL, HEAD, PAGE, TITLE, VIEW, cols, line, put, sheet_data, style_part, workbook, xf


READINGS = [('Monday', 3.1, 4.4, 5.2), ('Tuesday', 2.8, 3.9, 7.6), ('Wednesday', 3.4, 4.1, 4.9), ('Thursday', 1.2, 2.6, 4.0), ('Friday', 3.0, 8.1, 6.3), ('Saturday', 2.9, 3.7, 4.6), ('Sunday', 2.7, 3.3, 4.2)]
put('A1', 'Cold store 2, temperatures in week 3', TITLE)
put('A2', 'Readings from 2 to 7 degrees Celsius are allowed and are shown in green.')
line(4, ['Day', '06:00', '12:00', '18:00'], HEAD)
for r, row in enumerate(READINGS, 5):
    line(r, row, [CELL, 6, 6, 6])
put('A13', 'Other readings: check the door and call the service, 01632 960 145.')
sheet = VIEW + cols(16, 12, 12, 12) + sheet_data() + (
    '<conditionalFormatting sqref="B5:D11"><cfRule type="cellIs" dxfId="0" priority="1" operator="between"><formula>2</formula><formula>7</formula></cfRule></conditionalFormatting>') + PAGE
green = '<dxf><font><color rgb="FF1E5631"/></font><fill><patternFill><bgColor rgb="FFC6E8CC"/></patternFill></fill></dxf>'
save(target('xlsx'), workbook('Cold store temperatures', {'Week 3': sheet}, style_part('1F6F8B', [xf(164, 0, 0, 1)], '<numFmts count="1"><numFmt numFmtId="164" formatCode="0.0"/></numFmts>', dxfs=[green])))
