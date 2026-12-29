#!/usr/bin/env python3
"""Tender for a kitchen renovation (DOCX). The price table starts on a new page, the break belongs to its first paragraph."""
from docx import document, p, section, table
from office import save, target

body = (
    p('Kitchen renovation, community centre', 'Title')
    + p('Description of the work', 'Heading1')
    + p('The kitchen of the Sampletown community centre was built in 1994. It is used for courses, parties and the weekly lunch for pensioners. The cupboards and the floor are to be replaced, the walls get new tiles.')
    + p('The work takes place in the summer holidays, from 13 July to 14 August 2026. The rest of the building stays open during this time.')
    + p('Conditions', 'Heading1')
    + p('Please visit the kitchen before you send an offer. Alice Example shows the rooms on 11 and 12 February between 09:00 and 12:00.')
    + p('Fill in the price table on the next page and return only that page. The price must include delivery, installation and the removal of the old furniture.')
    + table([700, 4760, 1600, 2000], [('No.', 'Work', 'Quantity', 'Price in euros'), ('1', 'Remove cupboards and floor', '1', ''), ('2', 'Floor tiles, non-slip', '34 square metres', ''),
                                      ('3', 'Wall tiles, white', '21 square metres', ''), ('4', 'Base units with worktop', '6 metres', ''), ('5', 'Wall units', '4 metres', ''),
                                      ('6', 'Sink with tap', '2', ''), ('', 'Total', '', '')], '<w:pageBreakBefore/>')
    + p('Offers have to arrive by 13 March 2026.', 'BodyText', '<w:spacing w:before="240"/>') + p('Company, date and signature: ______________________________') + section())
save(target('docx'), document('Kitchen renovation: tender', body))
