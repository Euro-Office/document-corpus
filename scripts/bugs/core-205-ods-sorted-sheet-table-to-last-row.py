#!/usr/bin/env python3
"""Book list (ODS) that was sorted as a whole sheet, so the file holds a sort range up to the last row."""
from ods import automatic, cell, row, styles, table
from office import odf, save, target

COLOUR, WIDTHS, HEIGHTS = '#582f0e', [6, 4.5, 2.5, 2.5], {'Row': 0.6}
BOOKS = [('A Year in the Garden', 'Example, Alice', 2019, 'B2'), ('Birds of the Coast', 'Sample, Bob', 2008, 'C1'), ('Bread at Home', 'Muster, Carol', 2021, 'B1'), ('Knots and Ropes', 'Test, Dan', 1997, 'D4'),
         ('Letters from the Island', 'Example, Erin', 2014, 'A3'), ('Maps for Beginners', 'Sample, Frank', 2003, 'D1'), ('Night Trains', 'Muster, Grace', 2023, 'A1'), ('Small Repairs', 'Test, Heidi', 2011, 'D2'),
         ('The Old Lighthouse', 'Example, Ivan', 1988, 'A2'), ('Walking in Winter', 'Sample, Judy', 2016, 'C3')]

rows = row(*(cell(t, 'Head') for t in ('Title', 'Author', 'Year', 'Shelf'))) + ''.join(row(*(cell(v, 'Cell') for v in book)) for book in BOOKS)
# Written by LibreOffice when all columns are selected and sorted
ranges = ('<table:database-ranges><table:database-range table:name="__Anonymous_Sheet_DB__0" table:target-range-address="Books.A1:Books.D1048576" table:contains-header="true">'
          '<table:sort><table:sort-by table:field-number="0" table:data-type="automatic"/></table:sort></table:database-range></table:database-ranges>')
save(target('ods'), odf('spreadsheet', 'Book list', automatic(WIDTHS, HEIGHTS, COLOUR), table('Books', WIDTHS, rows) + ranges, styles()))
