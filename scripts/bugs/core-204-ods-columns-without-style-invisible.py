#!/usr/bin/env python3
"""Results of a fun run (ODS), written like an export from another program: the columns have no style."""
from ods import automatic, cell, row, styles, table
from office import odf, save, target

COLOUR, WIDTHS, HEIGHTS = '#bc4749', [], {'Row': 0.6}
RUNNERS = [('Alice', 'Sampletown', '21:14'), ('Judy', 'Newtown', '21:52'), ('Bob', 'Sampletown', '22:08'), ('Erin', 'Oldtown', '22:31'), ('Frank', 'Newtown', '23:05'), ('Carol', 'Sampletown', '23:47'),
           ('Heidi', 'Oldtown', '24:10'), ('Dan', 'Sampletown', '24:12'), ('Ivan', 'Newtown', '25:39'), ('Grace', 'Oldtown', '26:02')]

rows = row(cell('Sampletown fun run', 'Title')) + row(cell('Results over 5 km, 12 April 2026')) + row() + row(*(cell(t, 'Head') for t in ('Place', 'Name', 'Town', 'Time')))
rows += ''.join(row(cell(n, 'Num'), *(cell(t, 'Cell') for t in runner)) for n, runner in enumerate(RUNNERS, 1))
body = table('Results', WIDTHS, '<table:table-column table:number-columns-repeated="4"/>' + rows)
save(target('ods'), odf('spreadsheet', 'Results of the fun run', automatic(WIDTHS, HEIGHTS, COLOUR), body, styles()))
