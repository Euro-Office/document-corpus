#!/usr/bin/env python3
"""Room plan (ODS) with a note whose position is left of and above the cell that holds it."""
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


HEIGHTS, WIDTHS = {'Row': 0.7}, {'A': 1.9}
DAYS = ('Mon', 'Tue', 'Wed', 'Thu', 'Fri')
GROUPS = ('Choir', '', 'Yoga', '', 'Chess', '', 'Drawing')

# The note belongs to D8 and starts 1 cm left of and 0.2 cm above this cell
note = ('<draw:rect draw:z-index="0" draw:style-name="Note" svg:x="-1cm" svg:y="-0.2cm" svg:width="3.8cm" svg:height="1.2cm">'
        '<text:p>Closed for cleaning</text:p></draw:rect>')
rows = row(cell('Room plan, community centre', 'Title')) + row(cell()) + row(*(cell(t, 'Head') for t in ('Time',) + DAYS))
for n in range(8):
    rows += row(cell(f'{n + 9}:00', 'Cell'), *(cell(None, 'Cell', inner=note) if (n, d) == (4, 2) else cell('' if n in (4, 5) else GROUPS[(2 * n + 3 * d) % 7], 'Cell') for d in range(5)))
# All columns have the same width, so they are written as one run
body = table('Room plan', '', '<table:table-column table:style-name="ColA" table:number-columns-repeated="8"/>' + rows)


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
    + cell_style('Text') + cell_style('Title', '', 'fo:font-size="16pt" fo:font-weight="bold" fo:color="#7a4a1f"')
    + cell_style('Head', f'{line} fo:background-color="#7a4a1f"', 'fo:font-weight="bold" fo:color="#ffffff"')
    + cell_style('Cell', line))
styles = (
    FONTS + '<office:styles><style:default-style style:family="table-cell"><style:text-properties style:font-name="Liberation Sans" fo:font-size="10pt" fo:language="en" fo:country="GB"/></style:default-style>'
    '<style:style style:name="Default" style:family="table-cell"/></office:styles><office:automatic-styles><style:page-layout style:name="Page">'
    '<style:page-layout-properties fo:page-width="21cm" fo:page-height="29.7cm" fo:margin="2cm" style:print-orientation="portrait"/>'
    '<style:header-style/><style:footer-style/></style:page-layout></office:automatic-styles>'
    '<office:master-styles><style:master-page style:name="Default" style:page-layout-name="Page"/></office:master-styles>')
save(target('ods'), odf('spreadsheet', 'Room plan', automatic, body, styles))
