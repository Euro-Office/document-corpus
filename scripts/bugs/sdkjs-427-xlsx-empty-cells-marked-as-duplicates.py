#!/usr/bin/env python3
"""Seating list (XLSX): a rule marks seat numbers that are given twice. Three guests have no seat yet."""
from office import save, target
from xlsx import CELL, HEAD, PAGE, TITLE, VIEW, cols, line, put, sheet_data, style_part, workbook

GUESTS = [('Alice Example', 12), ('Bob Example', 13), ('Carol Example', None), ('Dan Example', 7), ('Erin Example', 13), ('Frank Example', None), ('Grace Example', 21), ('Hana Example', 22), ('Ivan Example', None), ('Judy Example', 8)]
put('A1', 'Seating list, summer concert', TITLE)
put('A2', 'Red: the seat is given twice. Empty: the guest has no seat yet.')
line(4, ['Guest', 'Seat'], HEAD)
for n, guest in enumerate(GUESTS, 5):
    line(n, guest, CELL)
last = 4 + len(GUESTS)
rule = f'<conditionalFormatting sqref="B5:B{last}"><cfRule type="expression" dxfId="0" priority="1"><formula>COUNTIF($B$5:$B${last},B5)&gt;1</formula></cfRule></conditionalFormatting>'
red = '<dxf><font><color rgb="FF9C0006"/></font><fill><patternFill patternType="solid"><bgColor rgb="FFFF9E9E"/></patternFill></fill></dxf>'
save(target('xlsx'), workbook('Seating list', {'Seats': VIEW + cols(24, 12) + sheet_data() + rule + PAGE}, style_part('7B1E3A', dxfs=[red])))
