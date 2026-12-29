#!/usr/bin/env python3
"""Reading list (ODS) with document properties: title, subject, description, author, dates and one property of its own."""
from ods import automatic, cell, row, styles, table
from office import odf, save, target

COLOUR, WIDTHS, HEIGHTS = '#7a3e12', [7.5, 4.5, 2.5], {'Row': 0.6}
BOOKS = [('A week by the lake', 'Alice Example', 2019), ('The green staircase', 'Bob Sample', 2021), ('Letters from the harbour', 'Carol Placeholder', 2016),
         ('Bread and rain', 'Dan Specimen', 2023), ('Seven small islands', 'Erin Template', 2020), ('The last tram', 'Frank Muster', 2024)]

rows = row(cell('Reading list, spring 2026', 'Title')) + row(cell('Book group of the Sampletown library, every first Tuesday at 19:00')) + row()
rows += row(*(cell(t, 'Head') for t in ('Book', 'Author', 'Year')))
rows += ''.join(row(cell(book, 'Cell'), cell(author, 'Cell'), cell(year, 'Cell', shown=str(year))) for book, author, year in BOOKS)
rows += row() + row(cell('Suggestions for autumn: books@example.org'))
files = odf('spreadsheet', 'Reading list, spring 2026', automatic(WIDTHS, HEIGHTS, COLOUR), table('Books', WIDTHS, rows), styles())
files['meta.xml'] = files['meta.xml'].replace('</dc:title>', '</dc:title><dc:subject>Book group</dc:subject><dc:description>Agreed on 13 January, print 20 copies</dc:description>'
                                              '<meta:user-defined meta:name="Department" meta:value-type="string">Library</meta:user-defined>')
save(target('ods'), files)
