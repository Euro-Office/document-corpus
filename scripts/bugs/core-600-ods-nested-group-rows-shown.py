#!/usr/bin/env python3
"""Event budget (ODS): the rows of an area are folded away, together with an open group inside it."""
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


HIDDEN = ' table:visibility="collapse"'
HEIGHTS, WIDTHS = {'Row': 0.6}, {'A': 7, 'B': 3, 'C': 3}


def item(name, planned, actual, attrs=''):
    return row(cell(name, 'Cell'), cell(planned, 'Num'), cell(actual, 'Num'), attrs=attrs)


def total(name, first, last, planned, actual):
    return row(cell(name, 'Sum'), cell(planned, 'Sum', f'SUM([.B{first}:.B{last}])'), cell(actual, 'Sum', f'SUM([.C{first}:.C{last}])'))


rows = (
    row(cell('Street party budget 2026', 'Title')) + row(cell('Details of the stage are folded away, see the total in row 11.')) + row(cell())
    + row(*(cell(t, 'Head') for t in ('Item', 'Planned', 'Actual')))
    # Closed group, rows 5 to 10. The group inside it, rows 6 to 8, is open, but its rows are hidden with the outer group
    + '<table:table-row-group table:display="false">' + item('Stage rental', 900, 950, HIDDEN)
    + '<table:table-row-group>' + item('Sound: speakers', 240, 240, HIDDEN) + item('Sound: microphones', 80, 95, HIDDEN) + item('Sound: technician', 300, 280, HIDDEN)
    + '</table:table-row-group>' + item('Lights', 150, 130, HIDDEN) + item('Power supply', 110, 110, HIDDEN) + '</table:table-row-group>'
    + total('Total stage', 5, 10, 1780, 1805)
    + item('Tables and benches', 320, 320) + item('Drinks', 700, 655) + item('Posters and flyers', 90, 74) + item('Insurance', 210, 210)
    + total('Total other costs', 12, 15, 1320, 1259)
    + row(cell('All costs', 'Sum'), cell(3100, 'Sum', '[.B11]+[.B16]'), cell(3064, 'Sum', '[.C11]+[.C16]')))
body = table('Budget', 'ABC', rows)


def cell_style(name, cell='', text='', para='', data=''):
    return (f'<style:style style:name="{name}" style:family="table-cell" style:parent-style-name="Default"{data}><style:table-cell-properties style:vertical-align="middle" {cell}/>'
            f'<style:paragraph-properties {para}/><style:text-properties {text}/></style:style>')


line = 'fo:border="0.5pt solid #b0b7bc"'
automatic = (
    '<style:style style:name="Sheet" style:family="table" style:master-page-name="Default"><style:table-properties table:display="true"/></style:style>'
    + ''.join(f'<style:style style:name="Col{c}" style:family="table-column"><style:table-column-properties style:column-width="{w}cm"/></style:style>' for c, w in WIDTHS.items())
    + ''.join(f'<style:style style:name="{n}" style:family="table-row"><style:table-row-properties style:row-height="{h}cm" style:use-optimal-row-height="false"/></style:style>' for n, h in HEIGHTS.items())
    + '<number:number-style style:name="Number"><number:number number:decimal-places="0" number:min-decimal-places="0" number:min-integer-digits="1" number:grouping="true"/></number:number-style>'
    + cell_style('Text') + cell_style('Title', '', 'fo:font-size="16pt" fo:font-weight="bold" fo:color="#7a3e12"')
    + cell_style('Head', f'{line} fo:background-color="#7a3e12"', 'fo:font-weight="bold" fo:color="#ffffff"')
    + cell_style('Cell', line) + cell_style('Num', line, data=' style:data-style-name="Number"')
    + cell_style('Sum', f'{line} fo:background-color="#e8edf0"', 'fo:font-weight="bold"', data=' style:data-style-name="Number"'))
styles = (
    FONTS + '<office:styles><style:default-style style:family="table-cell"><style:text-properties style:font-name="Liberation Sans" fo:font-size="10pt" fo:language="en" fo:country="GB"/></style:default-style>'
    '<style:style style:name="Default" style:family="table-cell"/></office:styles><office:automatic-styles><style:page-layout style:name="Page">'
    '<style:page-layout-properties fo:page-width="21cm" fo:page-height="29.7cm" fo:margin="2cm" style:print-orientation="portrait"/>'
    '<style:header-style/><style:footer-style/></style:page-layout></office:automatic-styles>'
    '<office:master-styles><style:master-page style:name="Default" style:page-layout-name="Page"/></office:master-styles>')
save(target('ods'), odf('spreadsheet', 'Street party budget', automatic, body, styles))
