#!/usr/bin/env python3
"""Parcel costs (XLSX): the prices per weight step are written into the formula as an array of two rows and four columns."""
from office import save, target
from xlsx import CELL, HEAD, NUM, PAGE, SUM, TITLE, VIEW, cols, line, put, sheet_data, style_part, workbook

STEPS = '{0,2,5,10;4.9,6.9,9.9,14.9}'
PARCELS = [('P-001', 'Alice Example', 1.2, 4.9), ('P-002', 'Bob Example', 3.5, 6.9), ('P-003', 'Carol Example', 11.8, 14.9), ('P-004', 'Dan Example', 6.0, 9.9), ('P-005', 'Erin Example', 0.8, 4.9), ('P-006', 'Frank Example', 7.4, 9.9)]
put('A1', 'Parcels sent on 9 February 2026', TITLE)
put('A2', 'Postage: up to 2 kg 4.90, up to 5 kg 6.90, up to 10 kg 9.90, above 14.90')
line(4, ['Parcel', 'Recipient', 'Weight in kg', 'Postage'], HEAD)
for n, (number, name, weight, price) in enumerate(PARCELS, 5):
    line(n, [number, name, weight], [CELL, CELL, NUM])
    put(f'D{n}', price, NUM, f'LOOKUP(C{n},{STEPS})')
line(11, ['Total', None, None], SUM)
put('D11', sum(p[3] for p in PARCELS), SUM, 'SUM(D5:D10)')
save(target('xlsx'), workbook('Parcels', {'Parcels': VIEW + cols(12, 22, 16, 14) + sheet_data() + PAGE}, style_part('8A5A00')))
