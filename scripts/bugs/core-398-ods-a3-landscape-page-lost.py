#!/usr/bin/env python3
"""Year planner (ODS) for one landscape A3 page."""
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


HEIGHTS, WIDTHS = {'Row': 0.7}, {'A': 2.8}
MONTHS = ('January', 'February', 'March', 'April', 'May', 'June', 'July', 'August', 'September', 'October', 'November', 'December')
LENGTHS = (31, 28, 31, 30, 31, 30, 31, 31, 30, 31, 30, 31)
EVENTS = {(1, 1): 'closed', (1, 15): 'team day', (3, 9): 'stocktaking', (4, 3): 'closed', (4, 6): 'closed', (5, 1): 'closed', (6, 20): 'summer party', (9, 14): 'training', (12, 25): 'closed', (12, 26): 'closed'}

rows = row(cell('Year planner 2026', 'Title')) + row(*(cell(m, 'Head') for m in MONTHS))
for day in range(1, 32):
    rows += row(*(cell(f'{day} {EVENTS.get((m, day), "")}'.strip(), 'Cell') if day <= LENGTHS[m - 1] else cell() for m in range(1, 13)))
body = table('2026', 'A' * 12, rows)


def cell_style(name, cell='', text='', para='', data=''):
    return (f'<style:style style:name="{name}" style:family="table-cell" style:parent-style-name="Default"{data}><style:table-cell-properties style:vertical-align="middle" {cell}/>'
            f'<style:paragraph-properties {para}/><style:text-properties {text}/></style:style>')


line = 'fo:border="0.5pt solid #b0b7bc"'
automatic = (
    '<style:style style:name="Sheet" style:family="table" style:master-page-name="Default"><style:table-properties table:display="true"/></style:style>'
    + ''.join(f'<style:style style:name="Col{c}" style:family="table-column"><style:table-column-properties style:column-width="{w}cm"/></style:style>' for c, w in WIDTHS.items())
    + ''.join(f'<style:style style:name="{n}" style:family="table-row"><style:table-row-properties style:row-height="{h}cm" style:use-optimal-row-height="false"/></style:style>' for n, h in HEIGHTS.items())
    + cell_style('Text') + cell_style('Title', '', 'fo:font-size="16pt" fo:font-weight="bold" fo:color="#1f4f8a"')
    + cell_style('Head', f'{line} fo:background-color="#1f4f8a"', 'fo:font-weight="bold" fo:color="#ffffff"')
    + cell_style('Cell', line))
styles = (
    FONTS + '<office:styles><style:default-style style:family="table-cell"><style:text-properties style:font-name="Liberation Sans" fo:font-size="10pt" fo:language="en" fo:country="GB"/></style:default-style>'
    '<style:style style:name="Default" style:family="table-cell"/></office:styles><office:automatic-styles><style:page-layout style:name="Page">'
    '<style:page-layout-properties fo:page-width="42cm" fo:page-height="29.7cm" fo:margin="2cm" style:print-orientation="landscape"/>'
    '<style:header-style/><style:footer-style/></style:page-layout></office:automatic-styles>'
    '<office:master-styles><style:master-page style:name="Default" style:page-layout-name="Page"/></office:master-styles>')
save(target('ods'), odf('spreadsheet', 'Year planner', automatic, body, styles))
