#!/usr/bin/env python3
"""Inspection form (ODS): tall rows for handwritten notes, each area is a row group."""
from office import FONTS, escape, odf, save, target


def cell(value=None, style='Text', formula=''):
    f = f' table:formula="of:={escape(formula)}"' if formula else ''
    if value is None:
        return f'<table:table-cell table:style-name="{style}"/>'
    if isinstance(value, str):
        return f'<table:table-cell table:style-name="{style}" office:value-type="string"><text:p>{escape(value)}</text:p></table:table-cell>'
    return f'<table:table-cell table:style-name="{style}"{f} office:value-type="float" office:value="{value}"><text:p>{value:,}</text:p></table:table-cell>'


def row(*cells, attrs='', style='Row'):
    return f'<table:table-row table:style-name="{style}"{attrs}>' + ''.join(cells) + '</table:table-row>'


def table(name, columns, rows, attrs=''):
    return (f'<table:table table:name="{escape(name)}" table:style-name="Sheet"{attrs} xmlns:of="urn:oasis:names:tc:opendocument:xmlns:of:1.2">'
            + ''.join(f'<table:table-column table:style-name="Col{c}"/>' for c in columns) + rows + '</table:table>')


HEIGHTS, WIDTHS = {'Row': 0.6, 'Tall': 1.5}, {'A': 6, 'B': 2.5, 'C': 7}
AREAS = {'Swings': ('Chains and hooks', 'Seats', 'Ground below'), 'Climbing frame': ('Ropes', 'Screws and bolts', 'Platform'), 'Sand area': ('Sand clean', 'Wooden edge')}

rows = (row(cell('Playground inspection', 'Title')) + row(cell('Example Road, Sampletown. Date: ____________   Inspector: ____________________')) + row(cell())
        + row(*(cell(t, 'Head') for t in ('What to check', 'In order', 'Notes'))))
for area, checks in AREAS.items():
    # Rows with a fixed height of 1.5 cm leave room for handwriting. They are grouped so that an area can be folded away
    rows += row(cell(area, 'Sum'), cell(None, 'Sum'), cell(None, 'Sum'))
    rows += '<table:table-row-group>' + ''.join(row(cell(c, 'Cell'), cell('yes / no', 'Cell'), cell(None, 'Cell'), style='Tall') for c in checks) + '</table:table-row-group>'
rows += row(cell('Other remarks', 'Sum'), cell(None, 'Sum'), cell(None, 'Sum')) + row(cell('', 'Cell'), cell(None, 'Cell'), cell(None, 'Cell'), style='Tall')
body = table('Inspection', 'ABC', rows)


def cell_style(name, cell='', text='', para='', data=''):
    return (f'<style:style style:name="{name}" style:family="table-cell" style:parent-style-name="Default"{data}><style:table-cell-properties style:vertical-align="middle" {cell}/>'
            f'<style:paragraph-properties {para}/><style:text-properties {text}/></style:style>')


line = 'fo:border="0.5pt solid #b0b7bc"'
automatic = (
    '<style:style style:name="Sheet" style:family="table" style:master-page-name="Default"><style:table-properties table:display="true"/></style:style>'
    + ''.join(f'<style:style style:name="Col{c}" style:family="table-column"><style:table-column-properties style:column-width="{w}cm"/></style:style>' for c, w in WIDTHS.items())
    + ''.join(f'<style:style style:name="{n}" style:family="table-row"><style:table-row-properties style:row-height="{h}cm" style:use-optimal-row-height="false"/></style:style>' for n, h in HEIGHTS.items())
    + '<number:number-style style:name="Number"><number:number number:decimal-places="0" number:min-decimal-places="0" number:min-integer-digits="1" number:grouping="true"/></number:number-style>'
    + cell_style('Text') + cell_style('Title', '', 'fo:font-size="16pt" fo:font-weight="bold" fo:color="#1e6b52"')
    + cell_style('Head', f'{line} fo:background-color="#1e6b52"', 'fo:font-weight="bold" fo:color="#ffffff"')
    + cell_style('Cell', line) + cell_style('Num', line, data=' style:data-style-name="Number"')
    + cell_style('Sum', f'{line} fo:background-color="#e8edf0"', 'fo:font-weight="bold"', data=' style:data-style-name="Number"'))
styles = (
    FONTS + '<office:styles><style:default-style style:family="table-cell"><style:text-properties style:font-name="Liberation Sans" fo:font-size="10pt" fo:language="en" fo:country="GB"/></style:default-style>'
    '<style:style style:name="Default" style:family="table-cell"/></office:styles><office:automatic-styles><style:page-layout style:name="Page">'
    '<style:page-layout-properties fo:page-width="21cm" fo:page-height="29.7cm" fo:margin="2cm" style:print-orientation="portrait"/>'
    '<style:header-style/><style:footer-style/></style:page-layout></office:automatic-styles>'
    '<office:master-styles><style:master-page style:name="Default" style:page-layout-name="Page"/></office:master-styles>')
save(target('ods'), odf('spreadsheet', 'Playground inspection', automatic, body, styles))
