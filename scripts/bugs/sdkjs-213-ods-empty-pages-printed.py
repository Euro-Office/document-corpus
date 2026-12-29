#!/usr/bin/env python3
"""Seed list of a community garden (ODS). The calculation of the order stands far to the right and far below, with empty pages in between."""
from office import FONTS, escape, odf, save, target

# (row, column) of the first cell. A page holds six or seven columns and 50 to 60 rows
LIST, ORDER, NOTES = (1, 1), (4, 15), (120, 1)
SEEDS = [('Carrot', 'Nantes', 12, 2.4), ('Beetroot', 'Round red', 8, 2.1), ('Lettuce', 'Butterhead', 15, 1.9), ('Radish', 'Early scarlet', 10, 1.7),
         ('Pumpkin', 'Hokkaido', 6, 3.2), ('Bean', 'Runner bean', 9, 2.8), ('Pea', 'Sugar pea', 11, 2.6), ('Spinach', 'Winter giant', 7, 2.2), ('Kale', 'Curly green', 5, 2.5)]
cells = {}


def put(row, col, value, style='Cell'):
    cells[row, col] = (f'<table:table-cell table:style-name="{style}" office:value-type="string"><text:p>{escape(value)}</text:p></table:table-cell>' if isinstance(value, str) else
                       f'<table:table-cell table:style-name="{style}" office:value-type="float" office:value="{value:g}"><text:p>{value:g}</text:p></table:table-cell>')


def block(start, title, head, rows):
    r, c = start
    put(r, c, title, 'Title')
    for y, line in enumerate([head] + rows, r + 2):
        for x, value in enumerate(line, c):
            put(y, x, value, 'Cell' if y > r + 2 else 'Head')


block(LIST, 'Community garden Sampletown: seeds 2026', ('Plant', 'Variety', 'Beds'), [s[:3] for s in SEEDS])
block(ORDER, 'Order', ('Plant', 'Bags', 'Price', 'Cost'), [(n, beds * 2, price, round(beds * 2 * price, 2)) for n, _, beds, price in SEEDS])
block(NOTES, 'Notes from last year', ('Plant', 'Note'), [('Lettuce', 'Too many plants in June'), ('Pumpkin', 'Needs a bed with more sun'), ('Pea', 'Birds ate the first sowing')])


def repeat(kind, n):
    return f'<table:table-{kind} table:number-{kind}s-repeated="{n}"' if n > 1 else f'<table:table-{kind}'


rows, last = '', 0
for r in sorted({r for r, _ in cells}):
    if r > last + 1:
        rows += repeat('row', r - last - 1) + ' table:style-name="Row"><table:table-cell/></table:table-row>'
    rows, at, last = rows + '<table:table-row table:style-name="Row">', 0, r
    for c in sorted(c for q, c in cells if q == r):
        rows += (repeat('cell', c - at - 1).replace('number-cells', 'number-columns') + '/>' if c > at + 1 else '') + cells[r, c]
        at = c
    rows += '</table:table-row>'
body = '<table:table table:name="Seeds" table:style-name="Sheet"><table:table-column table:style-name="Col" table:number-columns-repeated="21"/>' + rows + '</table:table>'

cell = '<style:style style:name="{}" style:family="table-cell" style:parent-style-name="Default"><style:table-cell-properties {}/><style:text-properties {}/></style:style>'.format
automatic = (
    '<style:style style:name="Sheet" style:family="table" style:master-page-name="Default"><style:table-properties table:display="true"/></style:style>'
    '<style:style style:name="Col" style:family="table-column"><style:table-column-properties style:column-width="2.6cm"/></style:style>'
    '<style:style style:name="Row" style:family="table-row"><style:table-row-properties style:row-height="0.5cm" style:use-optimal-row-height="false"/></style:style>'
    + cell('Cell', '', '') + cell('Title', '', 'fo:font-size="14pt" fo:font-weight="bold" fo:color="#3b6b2f"') + cell('Head', 'fo:border-bottom="1pt solid #3b6b2f"', 'fo:font-weight="bold"'))
styles = (
    FONTS + '<office:styles><style:default-style style:family="table-cell"><style:text-properties style:font-name="Liberation Sans" fo:font-size="10pt" fo:language="en" fo:country="GB"/></style:default-style>'
    '<style:style style:name="Default" style:family="table-cell"/></office:styles><office:automatic-styles><style:page-layout style:name="Page">'
    '<style:page-layout-properties fo:page-width="21cm" fo:page-height="29.7cm" fo:margin="1.8cm" style:print-orientation="portrait"/>'
    '<style:header-style/><style:footer-style><style:header-footer-properties fo:min-height="0.8cm" fo:margin-top="0.3cm"/></style:footer-style></style:page-layout></office:automatic-styles>'
    '<office:master-styles><style:master-page style:name="Default" style:page-layout-name="Page"><style:footer><text:p>Page <text:page-number>1</text:page-number> of <text:page-count>1</text:page-count></text:p></style:footer></style:master-page></office:master-styles>')
save(target('ods'), odf('spreadsheet', 'Seeds 2026', automatic, body, styles))
