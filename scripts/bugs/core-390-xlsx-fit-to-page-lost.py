#!/usr/bin/env python3
"""Packing list for a trip (XLSX), set to print on one page."""
from office import save, target
from xlsx import CELL, HEAD, MARGINS, TITLE, VIEW, cols, line, put, sheet_data, style_part, workbook, xf

ITEMS = ['Tent', 'Tent pegs', 'Groundsheet', 'Sleeping bag', 'Sleeping mat', 'Pillow', 'Torch', 'Batteries', 'First aid kit', 'Sun cream', 'Insect spray', 'Water bottle', 'Camping stove', 'Gas bottle',
         'Matches', 'Saucepan', 'Frying pan', 'Plates', 'Cups', 'Cutlery', 'Tin opener', 'Washing-up liquid', 'Tea towel', 'Rubbish bags', 'Rope', 'Pocket knife', 'Repair tape', 'Map', 'Compass', 'Rain jacket']
put('A1', 'Packing list, summer camp 2026', TITLE)
put('A2', 'Everything on one page. Please bring the list to the meeting point.')
line(4, ['Number', 'Item', 'Pieces', 'Who brings it', 'Remarks'], HEAD)
for r in range(5, 69):
    n = r - 4
    line(r, [n, ITEMS[(n - 1) % 30] + ('' if n <= 30 else ', spare' if n <= 60 else ', reserve'), 1 + n * 7 % 5, f'Group {1 + n % 4}', 'Ask the camp leader' if n % 9 == 0 else 'Label it'], [6, CELL, 6, CELL, CELL])
sheet = '<sheetPr><pageSetUpPr fitToPage="1"/></sheetPr>' + VIEW + cols(10, 32, 10, 22, 32) + sheet_data() + MARGINS + '<pageSetup paperSize="9" orientation="portrait" fitToWidth="1" fitToHeight="1"/>'
save(target('xlsx'), workbook('Packing list', {'Packing list': sheet}, style_part('1E6B52', [xf(1, 0, 0, 1)])))
