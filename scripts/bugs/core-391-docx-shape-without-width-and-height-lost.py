#!/usr/bin/env python3
"""Parcel return form (DOCX). The box for the stamp is an old VML rectangle whose size is given by its right and bottom edge only."""
from docx import document, p, r, section, table
from office import save, target

VML = ' xmlns:v="urn:schemas-microsoft-com:vml"'
# No width and height: the edges are at 300 and 440 points, and at 10 and 90 points
stamp = ('<w:r><w:pict><v:rect id="stamp" style="position:absolute;margin-left:300pt;margin-top:10pt;margin-right:440pt;margin-bottom:90pt" fillcolor="#fff2cc" strokecolor="#7f6000" strokeweight="1.5pt"/></w:pict></w:r>')
line = '______________________________'
body = (
    p('Return form', 'Title') + p('Example Online Shop, returns department, 3 Sample Square, Sampletown')
    + p('Put this form into the parcel. The yellow box on the right is for the stamp of our warehouse, please leave it empty.')
    + p(stamp + r('Your details'), 'Heading1') + p(f'Name: {line}') + p(f'Order number: {line}') + p(f'Date: {line}')
    + p('Articles you send back', 'Heading1')
    + table([1500, 4060, 1200, 2300], [('Article', 'Name', 'Pieces', 'Reason (1 to 4)')] + [('', '', '', '')] * 5)
    + p('Reasons: 1 does not fit, 2 damaged, 3 wrong article, 4 other', 'BodyText', '<w:spacing w:before="120"/>')
    + p('How you get your money', 'Heading1') + p('We pay the amount back within 14 days, in the same way as you paid. Questions go to returns@example.org.') + section())
save(target('docx'), document('Return form', body, extra_ns=VML))
