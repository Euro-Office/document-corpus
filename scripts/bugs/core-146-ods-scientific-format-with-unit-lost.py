#!/usr/bin/env python3
"""Water analysis (ODS): small numbers in scientific notation with a unit in the number format."""
from office import FONTS, escape, odf, save, target

SAMPLES = (('Calcium', 1.85e-3, 2.1e-3), ('Magnesium', 4.2e-4, 5.0e-4), ('Sodium', 9.1e-4, 8.7e-4), ('Potassium', 6.4e-5, 7.7e-5), ('Nitrate', 2.9e-4, 3.3e-4), ('Iron', 1.8e-6, 3.6e-6))
HEIGHTS, WIDTHS = {'Row': 0.6}, dict.fromkeys('ABCD', 4)


def cell(value, style='Text'):
    return f'<table:table-cell table:style-name="{style}" office:value-type="string"><text:p>{escape(value)}</text:p></table:table-cell>'


def amount(value):
    return f'<table:table-cell table:style-name="Amount" office:value-type="float" office:value="{value}"><text:p>{value:.2E} mol/l</text:p></table:table-cell>'


def row(*cells):
    return '<table:table-row table:style-name="Row">' + ''.join(cells or ['<table:table-cell/>']) + '</table:table-row>'


rows = (row(cell('Water analysis, well at Mill Lane', 'Title')) + row(cell('Samples taken on 7 January and 8 April 2026.')) + row()
        + row(*(cell(t, 'Head') for t in ('Substance', 'January', 'April', 'Limit')))
        + ''.join(row(cell(name, 'Cell'), amount(first), amount(second), amount(5e-3)) for name, first, second in SAMPLES))
body = '<table:table table:name="Analysis" table:style-name="Sheet">' + ''.join(f'<table:table-column table:style-name="Col{c}"/>' for c in WIDTHS) + rows + '</table:table>'


def cell_style(name, cell='', text='', para='', data=''):
    return (f'<style:style style:name="{name}" style:family="table-cell" style:parent-style-name="Default"{data}><style:table-cell-properties style:vertical-align="middle" {cell}/>'
            f'<style:paragraph-properties {para}/><style:text-properties {text}/></style:style>')


line = 'fo:border="0.5pt solid #b0b7bc"'
automatic = (
    '<style:style style:name="Sheet" style:family="table" style:master-page-name="Default"><style:table-properties table:display="true"/></style:style>'
    + ''.join(f'<style:style style:name="Col{c}" style:family="table-column"><style:table-column-properties style:column-width="{w}cm"/></style:style>' for c, w in WIDTHS.items())
    + ''.join(f'<style:style style:name="{n}" style:family="table-row"><style:table-row-properties style:row-height="{h}cm" style:use-optimal-row-height="false"/></style:style>' for n, h in HEIGHTS.items())
    + '<number:number-style style:name="Amounts"><number:scientific-number number:decimal-places="2" number:min-decimal-places="2" number:min-integer-digits="1" number:min-exponent-digits="2"/>'
    '<number:text> mol/l</number:text></number:number-style>'
    + cell_style('Text') + cell_style('Title', '', 'fo:font-size="16pt" fo:font-weight="bold" fo:color="#1e6b52"')
    + cell_style('Head', f'{line} fo:background-color="#1e6b52"', 'fo:font-weight="bold" fo:color="#ffffff"')
    + cell_style('Cell', line) + cell_style('Amount', line, para='fo:text-align="end"', data=' style:data-style-name="Amounts"'))
styles = (
    FONTS + '<office:styles><style:default-style style:family="table-cell"><style:text-properties style:font-name="Liberation Sans" fo:font-size="10pt" fo:language="en" fo:country="GB"/></style:default-style>'
    '<style:style style:name="Default" style:family="table-cell"/></office:styles><office:automatic-styles><style:page-layout style:name="Page">'
    '<style:page-layout-properties fo:page-width="21cm" fo:page-height="29.7cm" fo:margin="2cm" style:print-orientation="portrait"/>'
    '<style:header-style/><style:footer-style/></style:page-layout></office:automatic-styles>'
    '<office:master-styles><style:master-page style:name="Default" style:page-layout-name="Page"/></office:master-styles>')
save(target('ods'), odf('spreadsheet', 'Water analysis', automatic, body, styles))
