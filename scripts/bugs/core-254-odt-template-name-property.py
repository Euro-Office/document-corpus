#!/usr/bin/env python3
"""Quotation (ODT) that was created from a template. The document properties name the template and the program."""
from odt import master, p, page, style, styles, table
from office import DATE, odf, save, target

ITEMS = [('Repaint window frames, white', 14, 48.0), ('Repair putty', 6, 22.5), ('Replace broken pane', 2, 85.0), ('Scaffolding, per day', 3, 110.0)]
net = sum(n * price for _, n, price in ITEMS)
automatic, offer = table('Offer', [7.5, 2.5, 3, 3], [('Work', 'Quantity', 'Price', 'Amount')] + [(w, str(n), f'{x:.2f}', f'{n * x:.2f}') for w, n, x in ITEMS]
                         + [('Net', '', '', f'{net:.2f}'), ('VAT 20%', '', '', f'{net * 0.2:.2f}'), ('Total in euros', '', '', f'{net * 1.2:.2f}')])
body = (
    p('Body', 'Carol Example<text:line-break/>3 Garden Street<text:line-break/>Sampletown') + p('Title', 'Quotation 2026-014')
    + p('Body', 'Dear Carol Example,', 'thank you for your enquiry of 8 January. We offer the following work on the windows of your house:') + offer
    + p('Body', 'The work takes three days. We can start in the week of 13 April if the weather is dry. This quotation is valid until 28 February 2026.',
        'Kind regards,', 'Bob Example<text:line-break/>Example Painters, 7 Station Road, Sampletown'))
named = (style('Title', 'fo:margin-top="1cm"', 'fo:font-size="17pt" fo:font-weight="bold"') + style('Body', 'fo:margin-top="0.4cm" fo:line-height="120%"') + style('Cell'))
files = odf('text', 'Quotation 2026-014', automatic, body, styles(named, page('Page'), master('Standard', 'Page')))
files['meta.xml'] = files['meta.xml'].replace('<office:meta>', '<office:meta><meta:generator>Sample Writer 4.2</meta:generator>'
                                              f'<meta:template xlink:type="simple" xlink:actuate="onRequest" xlink:title="Quotation painters" xlink:href="../templates/quotation.ott" meta:date="{DATE}"/>')
save(target('odt'), files)
