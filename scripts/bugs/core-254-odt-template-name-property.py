#!/usr/bin/env python3
"""Quotation (ODT) that was created from a template. The document properties name the template and the program."""
from office import DATE, FONTS, odf, save, target


def p(style, *lines):
    return ''.join(f'<text:p text:style-name="{style}">{t}</text:p>' for t in lines)


def table(name, widths, rows):
    """First row is the head. Returns the automatic styles and the table"""
    auto = f'<style:style style:name="{name}" style:family="table"><style:table-properties style:width="{sum(widths)}cm" fo:margin-top="0.3cm" fo:margin-bottom="0.3cm" table:align="left"/></style:style>'
    auto += ''.join(f'<style:style style:name="{name}.{i}" style:family="table-column"><style:table-column-properties style:column-width="{w}cm"/></style:style>' for i, w in enumerate(widths))
    auto += (f'<style:style style:name="{name}.Cell" style:family="table-cell"><style:table-cell-properties fo:padding="0.12cm" fo:border="0.5pt solid #7f8c8d"/></style:style>'
             f'<style:style style:name="{name}.Head" style:family="table-cell"><style:table-cell-properties fo:padding="0.12cm" fo:border="0.5pt solid #7f8c8d" fo:background-color="#dfe8ec"/></style:style>')
    auto += style(f'{name}.Label', '', 'fo:font-weight="bold"', 'Cell')
    xml = f'<table:table table:name="{name}" table:style-name="{name}">' + ''.join(f'<table:table-column table:style-name="{name}.{i}"/>' for i in range(len(widths)))
    for n, row in enumerate(rows):
        xml += '<table:table-row>' + ''.join(f'<table:table-cell table:style-name="{name}.{"Cell" if n else "Head"}" office:value-type="string">'
                                             f'{p("Cell" if n else f"{name}.Label", c)}</table:table-cell>' for c in row) + '</table:table-row>'
    return auto, xml + '</table:table>'


def style(name, para='', text='', parent='Standard', attrs=''):
    return (f'<style:style style:name="{name}" style:family="paragraph" style:parent-style-name="{parent}" {attrs}>'
            f'<style:paragraph-properties {para}/><style:text-properties {text}/></style:style>')


def page(name, size='fo:page-width="21cm" fo:page-height="29.7cm" style:print-orientation="portrait"', inner=''):
    return (f'<style:page-layout style:name="{name}"><style:page-layout-properties {size} fo:margin-top="2cm" fo:margin-bottom="2cm" '
            f'fo:margin-left="2.5cm" fo:margin-right="2.5cm"/>{inner}</style:page-layout>')


def master(name, layout, inner=''):
    return f'<style:master-page style:name="{name}" style:page-layout-name="{layout}">{inner}</style:master-page>'


def styles(named, layouts, masters):
    return (FONTS + '<office:styles><style:default-style style:family="paragraph"><style:text-properties style:font-name="Liberation Sans" fo:font-size="11pt" '
            'fo:language="en" fo:country="GB"/></style:default-style><style:style style:name="Standard" style:family="paragraph"/>'
            f'{named}</office:styles><office:automatic-styles>{layouts}</office:automatic-styles><office:master-styles>{masters}</office:master-styles>')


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
