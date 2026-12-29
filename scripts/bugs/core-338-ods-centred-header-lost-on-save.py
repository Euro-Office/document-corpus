#!/usr/bin/env python3
"""Swimming courses (ODS), three sheets: the header shows the sheet name, the footer the page number, both centred."""
from ods import PORTRAIT, automatic, cell, row, styles, table
from office import odf, save, target

COLOUR, WIDTHS, HEIGHTS = '#0b7285', [3, 3, 5.5, 4], {'Row': 0.7}
COURSES = {'Monday': [('15:00', '15:45', 'Beginners, age 5 to 7', 'Alice'), ('16:00', '16:45', 'Bronze badge', 'Bob'), ('17:00', '18:00', 'Water fitness', 'Carol')],
           'Wednesday': [('14:30', '15:15', 'Parents and toddlers', 'Alice'), ('15:30', '16:15', 'Beginners, age 5 to 7', 'Dan'), ('18:00', '19:00', 'Adults, front crawl', 'Bob')],
           'Saturday': [('9:00', '9:45', 'Bronze badge', 'Carol'), ('10:00', '11:00', 'Silver badge', 'Carol'), ('11:15', '12:00', 'Adults, beginners', 'Dan')]}


def sheet(day, courses):
    rows = row(cell('Swimming courses, spring 2026', 'Title')) + row() + row(*(cell(t, 'Head') for t in ('From', 'To', 'Course', 'Trainer')))
    return table(day, WIDTHS, rows + ''.join(row(*(cell(t, 'Cell') for t in c)) for c in courses))


# A header with a centre part only is one plain paragraph, without left, centre and right regions
gap = '<style:{0}-style><style:header-footer-properties fo:min-height="0.8cm" fo:margin-{1}="0.4cm"/></style:{0}-style>'
master = ('<style:header><text:p><text:sheet-name>Monday</text:sheet-name></text:p></style:header>'
          '<style:footer><text:p>Page <text:page-number>1</text:page-number></text:p></style:footer>')
save(target('ods'), odf('spreadsheet', 'Swimming courses', automatic(WIDTHS, HEIGHTS, COLOUR), ''.join(sheet(*s) for s in COURSES.items()),
                        styles(PORTRAIT, gap.format('header', 'bottom'), gap.format('footer', 'top'), master)))
