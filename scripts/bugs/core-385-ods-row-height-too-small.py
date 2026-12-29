#!/usr/bin/env python3
"""House rules of a tool library (ODS): long texts wrap, the rows fit their content, but the heights stored in the file are too small."""
from ods import automatic, cell, row, styles, table
from office import odf, save, target

COLOUR, WIDTHS, HEIGHTS = '#1f5f8b', [3, 9.5, 3], {'Row': 0.6}
RULES = [
    ('Borrowing', 'You can borrow up to five tools at a time. Bring your membership card. Children under 16 need an adult who signs for them.', 'All tools'),
    ('Returning', 'Return tools clean and dry on the day agreed. If you need a tool for longer, call us before the last day, we can add a week if nobody else is waiting for it.', 'All tools'),
    ('Damage', 'Tell us about any damage, even a small one. Do not repair a tool yourself. Normal wear costs you nothing.', 'All tools'),
    ('Power tools', 'We show you how to use the tool before you take it home. Wear glasses and ear protection. Saws and grinders are not lent out on the same day you become a member.', 'Drills, saws, grinders'),
    ('Ladders', 'Check the feet and the locks before every use. The longest ladder needs a car with a roof rack.', 'Ladders'),
    ('Garden', 'Empty the fuel tank and remove cut grass and soil before you return the machine. We charge 10 euros if we have to clean it.', 'Mowers, trimmers')]

rows = row(cell('House rules of the tool library', 'Title')) + row(cell('Open on Tuesdays and Fridays from 16:00 to 19:00, 3 Example Road, Sampletown')) + row()
rows += row(*(cell(t, 'Head') for t in ('Topic', 'Rule', 'Applies to')))
# The application sets the height of these rows from their content. The stored height fits one line only
rows += ''.join(row(*(cell(t, 'Cell') for t in rule), style='Fit') for rule in RULES)
fit = '<style:style style:name="Fit" style:family="table-row"><style:table-row-properties style:row-height="0.45cm" style:use-optimal-row-height="true"/></style:style>'
save(target('ods'), odf('spreadsheet', 'House rules of the tool library', automatic(WIDTHS, HEIGHTS, COLOUR, fit), table('Rules', WIDTHS, rows), styles()))
