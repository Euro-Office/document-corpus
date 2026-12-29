#!/usr/bin/env python3
"""Price list as a shop system exports it (XLSX): text is stored in the cells, not in the shared strings."""
from office import escape, save, target
from xlsx import CELL, HEAD, NUM, PAGE, TEXT, TITLE, VIEW, cells, cols, put, sheet_data, style_part, workbook

ITEMS = [('GT-101', 'Watering can', 'Garden', '10 l, green', 14.9), ('GT-114', 'Hand trowel', 'Garden', 'Steel, ash handle', 9.5), ('GT-120', 'Pruning shears', 'Garden', '20 cm', 22.0),
         ('HH-203', 'Storage box', 'Household', '45 l, with lid', 12.9), ('HH-210', 'Folding stool', 'Household', 'Beech', 29.0), ('HH-218', 'Clothes line', 'Household', '15 m', 6.8),
         ('OF-305', 'Desk lamp', 'Office', 'White', 34.5), ('OF-311', 'Letter tray', 'Office', 'A4, stackable', 5.9), ('OF-324', 'Cork board', 'Office', '60 x 40 cm', 18.0)]


def text(ref, value, style):
    cells[ref] = f'<c r="{ref}" s="{style}" t="inlineStr"><is><t>{escape(value)}</t></is></c>'


text('A1', 'Price list, spring 2026', TITLE)
text('A2', 'Exported from the shop system on 15 January 2026. Prices in euro with VAT.', TEXT)
for col, name in zip('ABCDE', ('Number', 'Item', 'Department', 'Details', 'Price')):
    text(f'{col}4', name, HEAD)
for r, item in enumerate(ITEMS, 5):
    for col, value in zip('ABCD', item):
        text(f'{col}{r}', value, CELL)
    put(f'E{r}', item[4], NUM)
sheet = VIEW + cols(12, 20, 16, 22, 12) + sheet_data() + PAGE
save(target('xlsx'), workbook('Price list', {'Prices': sheet}, style_part('27506B')))
