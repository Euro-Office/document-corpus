#!/usr/bin/env python3
"""Monthly report of a swimming pool (DOCX). The month and the year in its first lines are time fields."""
from docx import document, p, r, section, table
from office import save, target


def time(picture, shown, rpr=''):
    """TIME field, shown: the text it had when the file was saved"""
    return f'<w:fldSimple w:instr=" TIME \\@ &quot;{picture}&quot; ">{r(shown, rpr)}</w:fldSimple>'


body = (
    p('Monthly report, Sampletown swimming pool', 'Title')
    + p(r('Month: ') + time('MMMM', 'January', '<w:b/>')) + p(r('Year: ') + time('yyyy', '2026', '<w:b/>'))
    + table([4400, 2330, 2330], [('Visitors', 'This month', 'Month before'), ('Adults', '2,410', '1,985'), ('Children', '1,876', '1,702'), ('Schools and clubs', '940', '655'), ('Total', '5,226', '4,342')])
    + p('Operation', 'Heading1')
    + p('The pool was open on 29 days. It was closed on 1 January and on the 12th, when the filter of the small pool was cleaned.')
    + p('The average water temperature was 27.5 degrees in the large pool and 31 degrees in the small one. The heating used 6 percent less gas than in the same month last year.')
    + p('Staff', 'Heading1')
    + p('Two new lifeguards have started. All colleagues have repeated their first-aid training. The swimming course for beginners is fully booked until April.')
    + p('Prepared by Carol Example, pool@example.org') + section())
save(target('docx'), document('Monthly report', body))
