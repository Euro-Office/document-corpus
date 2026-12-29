#!/usr/bin/env python3
"""Delivery note (ODT) with a classification field in the header and order data marked as metadata in the text."""
from office import FONTS, odf, save, target


def p(style, *lines):
    return ''.join(f'<text:p text:style-name="{style}">{t}</text:p>' for t in lines)


def meta(n, text):
    """Text with an id that metadata can refer to"""
    return f'<text:meta xml:id="meta{n}">{text}</text:meta>'


ITEMS = [('EX-1104', 'Garden chair, folding, green', '24'), ('EX-1107', 'Garden table, 120 cm', '6'), ('EX-2310', 'Parasol with stand', '6'), ('EX-2315', 'Cushion, grey', '24')]
row = lambda name, cells: '<table:table-row>' + ''.join(
    f'<table:table-cell table:style-name="Cell" office:value-type="string">{p(name, c)}</table:table-cell>' for c in cells) + '</table:table-row>'
body = (
    p('Address', 'Example Garden Cafe', '14 Lake Road', '99999 Sampletown') + p('Title', 'Delivery note ' + meta(1, 'DN-2026-0117'))
    + p('Body', f'Order {meta(2, "PO 88213")} of {meta(3, "8 January 2026")}, delivered on {meta(4, "15 January 2026")} by our own van.')
    + '<table:table table:name="Items" table:style-name="Table"><table:table-column table:style-name="Col1"/><table:table-column table:style-name="Col2"/><table:table-column table:style-name="Col1"/>'
    + row('Head', ('Item number', 'Description', 'Quantity')) + ''.join(row('Value', (meta(5 + i, no), what, q)) for i, (no, what, q) in enumerate(ITEMS)) + '</table:table>'
    + p('Body', 'Place of delivery:') + p('Body', meta(9, 'Terrace at the back, gate code from the kitchen'))
    + p('Body', 'Please check the goods on the day of delivery and tell us about damage within three days: delivery@example.org or 01632 960 870.',
        'The goods stay our property until they are paid for. The invoice follows by post.')
    + p('Sign', 'Received by: ______________________________'))
automatic = (
    '<style:style style:name="Table" style:family="table"><style:table-properties style:width="16cm" fo:margin-top="0.5cm" fo:margin-bottom="0.3cm" table:align="left"/></style:style>'
    '<style:style style:name="Col1" style:family="table-column"><style:table-column-properties style:column-width="3.5cm"/></style:style>'
    '<style:style style:name="Col2" style:family="table-column"><style:table-column-properties style:column-width="9cm"/></style:style>'
    '<style:style style:name="Cell" style:family="table-cell"><style:table-cell-properties fo:padding="0.12cm" fo:border="0.5pt solid #7f8c8d"/></style:style>')


def style(name, para='', text=''):
    return (f'<style:style style:name="{name}" style:family="paragraph" style:parent-style-name="Standard">'
            f'<style:paragraph-properties {para}/><style:text-properties {text}/></style:style>')


styles = (
    FONTS + '<office:styles><style:default-style style:family="paragraph"><style:text-properties style:font-name="Liberation Sans" fo:font-size="11pt" fo:language="en" fo:country="GB"/></style:default-style>'
    '<style:style style:name="Standard" style:family="paragraph"/>'
    + style('Address') + style('Title', 'fo:margin-top="1.2cm"', 'fo:font-size="18pt" fo:font-weight="bold"') + style('Body', 'fo:margin-top="0.3cm" fo:line-height="120%"')
    + style('Head', '', 'fo:font-weight="bold"') + style('Value') + style('Sign', 'fo:margin-top="1.5cm"')
    + style('Letterhead', 'fo:border-bottom="1pt solid #3a6b5c" fo:padding-bottom="0.15cm"', 'fo:font-size="10pt" fo:color="#3a6b5c"')
    + '</office:styles><office:automatic-styles><style:page-layout style:name="Page"><style:page-layout-properties fo:page-width="21cm" fo:page-height="29.7cm" '
    'fo:margin-top="1.5cm" fo:margin-bottom="2cm" fo:margin-left="2.5cm" fo:margin-right="2.5cm"/>'
    '<style:header-style><style:header-footer-properties fo:min-height="1cm" fo:margin-bottom="1.2cm"/></style:header-style></style:page-layout></office:automatic-styles>'
    '<office:master-styles><style:master-page style:name="Standard" style:page-layout-name="Page"><style:header><text:p text:style-name="Letterhead">'
    'Example Garden Furniture, 2 Mill Lane, Sampletown. Classification: <text:meta-field xml:id="field1">For business partners</text:meta-field></text:p></style:header>'
    '</style:master-page></office:master-styles>')

save(target('odt'), odf('text', 'Delivery note DN-2026-0117', automatic, body, styles))
