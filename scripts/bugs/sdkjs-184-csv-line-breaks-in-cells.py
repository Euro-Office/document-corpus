#!/usr/bin/env python3
"""Branch list of a library (CSV in UTF-8, comma) whose addresses and opening hours have line breaks inside quoted cells."""
import csv, io
from office import target

ROWS = [
    ('Branch', 'Address', 'Opening hours', 'Phone'),
    ('Central', '1 Example Square\nSampletown', 'Mon to Fri 10:00-19:00\nSat 10:00-14:00', '01632 960 201'),
    ('Riverside', '48 Mill Lane\nSampletown', 'Tue to Fri 13:00-18:00', '01632 960 202'),
    ('Hillview', '7 Upper Road\nExampleville', 'Mon, Wed 14:00-18:00\nSat 10:00-13:00', '01632 960 203'),
    ('Mobile library', 'See timetable', 'Thu 09:00-16:00', '01632 960 204'),
]
text = io.StringIO()
csv.writer(text, lineterminator='\n').writerows(ROWS)
target('csv').write_bytes(text.getvalue().rstrip('\n').encode())  # no line break at the end, see core#160
print(target('csv'))
