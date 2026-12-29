#!/usr/bin/env python3
"""Delivery note (ODS): three high empty rows at the end of the sheet leave room for signature and stamp."""
from office import FONTS, escape, odf, save, target


def cell(value=None, style='Text', formula='', inner=''):
    f = f' table:formula="of:={escape(formula)}"' if formula else ''
    if value is None:
        return f'<table:table-cell table:style-name="{style}">{inner}</table:table-cell>'
    if isinstance(value, str):
        return f'<table:table-cell table:style-name="{style}"{f} office:value-type="string"><text:p>{escape(value)}</text:p></table:table-cell>'
    return f'<table:table-cell table:style-name="{style}"{f} office:value-type="float" office:value="{value}"><text:p>{value:,}</text:p></table:table-cell>'


def row(*cells, attrs='', style='Row'):
    return f'<table:table-row table:style-name="{style}"{attrs}>' + ''.join(cells) + '</table:table-row>'


def table(name, columns, rows, attrs='', style='Sheet'):
    return (f'<table:table table:name="{escape(name)}" table:style-name="{style}"{attrs} xmlns:of="urn:oasis:names:tc:opendocument:xmlns:of:1.2">'
            + ''.join(f'<table:table-column table:style-name="Col{c}"/>' for c in columns) + rows + '</table:table>')


HEIGHTS, WIDTHS = {'Row': 0.6, 'High': 1.8}, {'A': 2, 'B': 8, 'C': 3}
ITEMS = (('Desk lamp', 4), ('Extension lead, 5 m', 6), ('Filing box', 20), ('Office chair', 4), ('Whiteboard', 1))

box = ('<draw:rect draw:z-index="0" draw:style-name="Note" table:end-cell-address="$Delivery.$C$13" table:end-x="3cm" table:end-y="1.6cm" '
       'svg:x="0cm" svg:y="0.2cm" svg:width="13cm" svg:height="5cm"><text:p>Received by (name, signature, stamp)</text:p></draw:rect>').replace('$', '')
rows = row(cell('Delivery note 2026-017', 'Title')) + row(cell('Example Office Supplies to Sampletown Library')) + row(cell())
rows += row(*(cell(t, 'Head') for t in ('No.', 'Item', 'Quantity')))
rows += ''.join(row(cell(n, 'Cell'), cell(item, 'Cell'), cell(count, 'Cell')) for n, (item, count) in enumerate(ITEMS, 1))
rows += row(cell('Please check the delivery and sign below.'))
# Rows 11 to 13 are 1.8 cm high, 12 and 13 are empty. The rest of the sheet follows as one run and a last row, as LibreOffice writes it
empty = '<table:table-cell table:number-columns-repeated="3"/>'
rows += row(cell(None, inner=box), style='High') + row(empty, style='High') * 2
rows += row(empty, attrs=' table:number-rows-repeated="1048562"') + row(empty)
body = table('Delivery', 'ABC', rows)


def cell_style(name, cell='', text='', para='', data=''):
    return (f'<style:style style:name="{name}" style:family="table-cell" style:parent-style-name="Default"{data}><style:table-cell-properties style:vertical-align="middle" {cell}/>'
            f'<style:paragraph-properties {para}/><style:text-properties {text}/></style:style>')


line = 'fo:border="0.5pt solid #b0b7bc"'
automatic = (
    '<style:style style:name="Sheet" style:family="table" style:master-page-name="Default"><style:table-properties table:display="true"/></style:style>'
    + ''.join(f'<style:style style:name="Col{c}" style:family="table-column"><style:table-column-properties style:column-width="{w}cm"/></style:style>' for c, w in WIDTHS.items())
    + ''.join(f'<style:style style:name="{n}" style:family="table-row"><style:table-row-properties style:row-height="{h}cm" style:use-optimal-row-height="false"/></style:style>' for n, h in HEIGHTS.items())
    + '<style:style style:name="Note" style:family="graphic"><style:graphic-properties draw:fill="solid" draw:fill-color="#fff2b3" draw:stroke="solid" svg:stroke-color="#b38600" '
    'svg:stroke-width="0.03cm" draw:textarea-vertical-align="middle" draw:textarea-horizontal-align="center"/><style:paragraph-properties fo:text-align="center"/>'
    '<style:text-properties fo:font-size="10pt"/></style:style>'
    + cell_style('Text') + cell_style('Title', '', 'fo:font-size="16pt" fo:font-weight="bold" fo:color="#3a5a3a"')
    + cell_style('Head', f'{line} fo:background-color="#3a5a3a"', 'fo:font-weight="bold" fo:color="#ffffff"')
    + cell_style('Cell', line))
styles = (
    FONTS + '<office:styles><style:default-style style:family="table-cell"><style:text-properties style:font-name="Liberation Sans" fo:font-size="10pt" fo:language="en" fo:country="GB"/></style:default-style>'
    '<style:style style:name="Default" style:family="table-cell"/></office:styles><office:automatic-styles><style:page-layout style:name="Page">'
    '<style:page-layout-properties fo:page-width="21cm" fo:page-height="29.7cm" fo:margin="2cm" style:print-orientation="portrait"/>'
    '<style:header-style/><style:footer-style/></style:page-layout></office:automatic-styles>'
    '<office:master-styles><style:master-page style:name="Default" style:page-layout-name="Page"/></office:master-styles>')
save(target('ods'), odf('spreadsheet', 'Delivery note', automatic, body, styles))
