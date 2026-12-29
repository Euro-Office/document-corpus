#!/usr/bin/env python3
"""Offer for a kitchen (XLSX): a box for a sketch is merged over two columns and seven rows, the prices are left of it."""
from office import save, target
from xlsx import CELL, HEAD, NUM, PAGE, SUM, TITLE, VIEW, cols, line, put, sheet_data, style_part, workbook, xf

ITEMS = [('Base units', 1240), ('Wall units', 780), ('Worktop, oak', 465), ('Sink and tap', 219), ('Hob', 398), ('Delivery', 85), ('Assembly', 540)]
put('A1', 'Offer: new kitchen', TITLE)
put('A2', 'For Alice Example, Example Road 7, Sampletown. Valid until 31 March 2026.')
line(4, ['Item', 'Price in euro', 'Sketch', None], HEAD)
for r, (name, price) in enumerate(ITEMS, 5):
    line(r, [name, price, 'Sketch follows' if r == 5 else None, None], [CELL, NUM, 6, 6])
put('A12', 'Total', SUM)
put('B12', sum(price for _, price in ITEMS), SUM, 'SUM(B5:B11)')
sheet = VIEW + cols(24, 18, 20, 20) + sheet_data() + '<mergeCells count="2"><mergeCell ref="C4:D4"/><mergeCell ref="C5:D11"/></mergeCells>' + PAGE
save(target('xlsx'), workbook('Offer for a kitchen', {'Offer': sheet}, style_part('7A3E12', [xf(0, 0, 0, 1, '<alignment horizontal="center" vertical="center"/>')])))
