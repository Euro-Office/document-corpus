#!/usr/bin/env python3
"""Club budget (XLSX): grouped rows on two levels, one level of grouped columns."""
from office import save, target
from xlsx import CELL, HEAD, NUM, PAGE, SUM, TITLE, line, put, sheet_data, style_part, workbook, xf

BUDGET = {'Income': {'Members': [('Adults', [960, 940, 930, 950]), ('Children', [310, 325, 330, 320])],
                     'Events': [('Summer party', [0, 0, 840, 0]), ('Flea market', [0, 415, 0, 390])]},
          'Expenses': {'Hall': [('Rent', [600, 600, 600, 600]), ('Heating', [220, 90, 15, 180])],
                       'Equipment': [('Balls and nets', [85, 0, 140, 35]), ('First aid', [0, 42, 0, 0])]}}
put('A1', 'Club budget 2026', TITLE)
put('A2', 'Volleyball club, amounts in euros')
line(4, ['Item', 'Q1', 'Q2', 'Q3', 'Q4', 'Year'], HEAD)
attrs, row = {}, 5


def amounts(label, values, style):
    global row
    line(row, [label, *values], [CELL if style == NUM else 6] + [style] * 4)
    put(f'F{row}', sum(values), SUM, f'SUM(B{row}:E{row})')
    row += 1


for part, groups in BUDGET.items():
    total = [0] * 4
    for group, items in groups.items():
        for label, values in items:
            attrs[row] = ' outlineLevel="2"'
            amounts(label, values, NUM)
        subtotal = [sum(v[i] for _, v in items) for i in range(4)]
        total = [a + b for a, b in zip(total, subtotal)]
        attrs[row] = ' outlineLevel="1"'
        amounts(group, subtotal, SUM)
    amounts(f'{part}, total', total, SUM)
# The quarters are one group of columns, the items two levels of rows
widths = ''.join(f'<col min="{i}" max="{i}" width="{w}" customWidth="1"{level}/>' for i, (w, level) in enumerate([(26, '')] + [(11, ' outlineLevel="1"')] * 4 + [(12, '')], 1))
sheet = ('<sheetViews><sheetView showGridLines="0" workbookViewId="0"/></sheetViews><sheetFormatPr defaultRowHeight="15" outlineLevelRow="2" outlineLevelCol="1"/>'
         f'<cols>{widths}</cols>' + sheet_data(attrs) + PAGE)
save(target('xlsx'), workbook('Club budget', {'Budget': sheet}, style_part('5A3E85', [xf(0, 3, 3, 1)])))
