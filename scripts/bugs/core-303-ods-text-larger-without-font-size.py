#!/usr/bin/env python3
"""Sowing calendar (ODS): no style in the file gives a font size, so the text has the default size of 10 pt."""
from ods import automatic, cell, row, styles, table
from office import odf, save, target

COLOUR, WIDTHS, HEIGHTS = '#386641', [3, 2.5, 2.5, 2.5, 5], {'Row': 0.55}
SEEDS = [('Broad beans', 'February', 'direct', 'May', 'Does not mind frost'), ('Carrots', 'March', 'direct', 'July', 'Thin out to 4 cm'), ('Tomatoes', 'March', 'indoors', 'August', 'Plant out after 15 May'),
         ('Courgettes', 'April', 'indoors', 'July', 'One plant per square metre'), ('Lettuce', 'April', 'direct', 'June', 'Sow again every 3 weeks'), ('Beetroot', 'April', 'direct', 'August', 'Soak the seeds overnight'),
         ('French beans', 'May', 'direct', 'August', 'Needs warm soil'), ('Kale', 'May', 'direct', 'November', 'Tastes better after frost'), ('Winter lettuce', 'August', 'direct', 'October', 'Cover with fleece')]

rows = row(cell('Sowing calendar for the school garden', 'Title')) + row(cell('Class 4b looks after beds 1 to 6, class 5a after beds 7 to 12.')) + row()
rows += row(*(cell(t, 'Head') for t in ('Vegetable', 'Sow in', 'Where', 'Harvest', 'Remarks'))) + ''.join(row(*(cell(t, 'Cell') for t in s)) for s in SEEDS)
look = automatic(WIDTHS, HEIGHTS, COLOUR).replace('fo:font-size="16pt" ', '')
save(target('ods'), odf('spreadsheet', 'Sowing calendar', look, table('Calendar', WIDTHS, rows), styles(size='')))
