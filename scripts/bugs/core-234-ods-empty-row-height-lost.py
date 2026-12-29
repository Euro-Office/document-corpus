#!/usr/bin/env python3
"""Damage report (ODS): empty rows of 1.2 cm leave room for a sketch and for a description by hand."""
from ods import automatic, cell, row, styles, table
from office import odf, save, target

COLOUR, WIDTHS, HEIGHTS = '#a4161a', [5, 5, 5.5], {'Row': 0.7, 'Space': 1.2}


def space(count):
    """Empty rows with a fixed height, stored once with a repeat count"""
    return row(f'<table:table-cell table:number-columns-repeated="{len(WIDTHS)}"/>', style='Space', attrs=f' table:number-rows-repeated="{count}"')


rows = row(cell('Damage report', 'Title')) + row(cell('Car sharing Sampletown, report@example.org')) + row() + row(*(cell(t, 'Head') for t in ('Car', 'Driver', 'Date and time')))
rows += row(*[cell(None, 'Cell')] * 3, style='Space') + row() + row(cell('Sketch of the accident', 'Sum'), cell(None, 'Sum'), cell(None, 'Sum')) + space(6)
rows += row(cell('What happened?', 'Sum'), cell(None, 'Sum'), cell(None, 'Sum')) + space(5) + row(cell('Signature', 'Sum'), cell(None, 'Sum'), cell(None, 'Sum'))
save(target('ods'), odf('spreadsheet', 'Damage report', automatic(WIDTHS, HEIGHTS, COLOUR), table('Report', WIDTHS, rows), styles()))
