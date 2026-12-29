#!/usr/bin/env python3
"""Cleaning rota (ODS): the title row and the rows between the floors are coloured up to the last column of the sheet."""
from ods import automatic, cell, cell_style, row, styles, table
from office import odf, save, target

COLOUR, WIDTHS, HEIGHTS = '#264653', [4, 4, 4, 4], {'Row': 0.65, 'Tall': 1}
FLOORS = {'Ground floor': ('Entrance hall', 'Bicycle room', 'Laundry'), 'First floor': ('Corridor', 'Shared kitchen', 'Windows'), 'Second floor': ('Corridor', 'Roof terrace', 'Windows')}
PEOPLE = ('Alice', 'Bob', 'Carol', 'Dan', 'Erin')
COLUMNS = 16384


def band(text, style, height='Row'):
    """The whole row is formatted: one repeated empty cell reaches the last column"""
    return row(cell(text, style), cell(None, style, attrs=f' table:number-columns-repeated="{COLUMNS - 1}"'), style=height)


rows = band('Cleaning rota, March 2026', 'Band', 'Tall') + row(cell('Please do your job by Sunday evening and tick it off.')) + row(*(cell(t, 'Head') for t in ('Job', 'Week 10', 'Week 11', 'Week 12')))
n = 0
for floor, jobs in FLOORS.items():
    rows += band(floor, 'Floor')
    for job in jobs:
        rows += row(cell(job, 'Cell'), *(cell(PEOPLE[(n + week) % 5], 'Cell') for week in range(3)))
        n += 1
look = cell_style('Band', f'fo:background-color="{COLOUR}"', 'fo:font-size="16pt" fo:font-weight="bold" fo:color="#ffffff"') + cell_style('Floor', 'fo:background-color="#cfe3e0"', 'fo:font-weight="bold"')
body = table('Rota', WIDTHS, f'<table:table-column table:style-name="Col0" table:number-columns-repeated="{COLUMNS - len(WIDTHS)}"/>' + rows)
save(target('ods'), odf('spreadsheet', 'Cleaning rota', automatic(WIDTHS, HEIGHTS, COLOUR, look), body, styles()))
