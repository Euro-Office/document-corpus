#!/usr/bin/env python3
"""Stock list (ODS) with a second block far below the list, after 4,980 empty rows."""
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


HEIGHTS, WIDTHS = {'Row': 0.6}, {'A': 3, 'B': 7, 'C': 3}
TOOLS = [('T-101', 'Cordless drill', 4), ('T-102', 'Jigsaw', 2), ('T-103', 'Belt sander', 1), ('T-104', 'Ladder, 3 m', 3), ('T-105', 'Hedge trimmer', 2), ('T-106', 'Pressure washer', 1),
         ('T-107', 'Tile cutter', 1), ('T-108', 'Wheelbarrow', 5), ('T-109', 'Spirit level', 6), ('T-110', 'Extension lead, 25 m', 4)]
RETIRED = [('T-004', 'Hand drill', 1), ('T-017', 'Old ladder, 5 m', 1), ('T-023', 'Petrol mower', 2)]
HEADS = ('Number', 'Tool', 'Pieces')


def block(title, tools):
    return row(cell(title, 'Title')) + row(*(cell(t, 'Head') for t in HEADS)) + ''.join(row(cell(a, 'Cell'), cell(b, 'Cell'), cell(c, 'Num')) for a, b, c in tools)


# The second block starts in row 5001: the space between is reserved for new tools and saved as one repeated empty row
used = len(TOOLS) + 2
body = table('Stock', 'ABC', block('Stock list of the tool library', TOOLS)
             + row('<table:table-cell table:number-columns-repeated="3"/>', attrs=f' table:number-rows-repeated="{5000 - used}"')
             + block('Tools no longer lent out', RETIRED))


def cell_style(name, cell='', text='', para='', data=''):
    return (f'<style:style style:name="{name}" style:family="table-cell" style:parent-style-name="Default"{data}><style:table-cell-properties style:vertical-align="middle" {cell}/>'
            f'<style:paragraph-properties {para}/><style:text-properties {text}/></style:style>')


line = 'fo:border="0.5pt solid #b0b7bc"'
automatic = (
    '<style:style style:name="Sheet" style:family="table" style:master-page-name="Default"><style:table-properties table:display="true"/></style:style>'
    + ''.join(f'<style:style style:name="Col{c}" style:family="table-column"><style:table-column-properties style:column-width="{w}cm"/></style:style>' for c, w in WIDTHS.items())
    + ''.join(f'<style:style style:name="{n}" style:family="table-row"><style:table-row-properties style:row-height="{h}cm" style:use-optimal-row-height="false"/></style:style>' for n, h in HEIGHTS.items())
    + '<number:number-style style:name="Number"><number:number number:decimal-places="0" number:min-decimal-places="0" number:min-integer-digits="1" number:grouping="true"/></number:number-style>'
    + cell_style('Text') + cell_style('Title', '', 'fo:font-size="16pt" fo:font-weight="bold" fo:color="#27506b"')
    + cell_style('Head', f'{line} fo:background-color="#27506b"', 'fo:font-weight="bold" fo:color="#ffffff"')
    + cell_style('Cell', line) + cell_style('Num', line, data=' style:data-style-name="Number"')
    + cell_style('Sum', f'{line} fo:background-color="#e8edf0"', 'fo:font-weight="bold"', data=' style:data-style-name="Number"'))
styles = (
    FONTS + '<office:styles><style:default-style style:family="table-cell"><style:text-properties style:font-name="Liberation Sans" fo:font-size="10pt" fo:language="en" fo:country="GB"/></style:default-style>'
    '<style:style style:name="Default" style:family="table-cell"/></office:styles><office:automatic-styles><style:page-layout style:name="Page">'
    '<style:page-layout-properties fo:page-width="21cm" fo:page-height="29.7cm" fo:margin="2cm" style:print-orientation="portrait"/>'
    '<style:header-style/><style:footer-style/></style:page-layout></office:automatic-styles>'
    '<office:master-styles><style:master-page style:name="Default" style:page-layout-name="Page"/></office:master-styles>')
save(target('ods'), odf('spreadsheet', 'Stock list of the tool library', automatic, body, styles))
