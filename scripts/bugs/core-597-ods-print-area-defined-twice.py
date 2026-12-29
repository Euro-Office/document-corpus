#!/usr/bin/env python3
"""Price list (ODS), saved from XLSX before: the print area stands in the sheet and again as a named range."""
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


HEIGHTS, WIDTHS = {'Row': 0.6}, {'A': 6, 'B': 3, 'C': 3, 'D': 1, 'E': 5}
LISTS = {'Herbs': [('Basil', 3, 14), ('Chives', 2, 30), ('Mint', 3, 22), ('Rosemary', 5, 9), ('Thyme', 4, 17)], 'Shrubs': [('Hazel', 18, 6), ('Hydrangea', 24, 8), ('Lilac', 27, 4), ('Privet', 9, 40)],
         'Trees': [('Apple', 49, 5), ('Cherry', 54, 3), ('Pear', 47, 4), ('Plum', 45, 6)]}


def sheet(name, plants, both):
    rows = row(cell(f'{name}: price list 2026', 'Title')) + row(cell()) + row(*(cell(t, 'Head') for t in ('Plant', 'Price in euros', 'In stock')), cell(), cell('Supplier (internal)', 'Head'))
    rows += ''.join(row(cell(p, 'Cell'), cell(price, 'Num'), cell(stock, 'Num'), cell(), cell(f'Example Nursery {n % 2 + 1}', 'Cell')) for n, (p, price, stock) in enumerate(plants))
    last = len(plants) + 3
    # The same print area as a name of the sheet, left over from an XLSX file. The last sheet has it only here
    name_range = (f'<table:named-expressions><table:named-range table:name="_xlnm.Print_Area" table:base-cell-address="${name}.$A$1" '
                  f'table:cell-range-address="${name}.$A$1:.$C${last}" table:range-usable-as="print-range"/></table:named-expressions>')
    return table(name, 'ABCDE', rows + name_range, f' table:print-ranges="{name}.A1:{name}.C{last}"' if both else '')


body = ''.join(sheet(name, plants, name != 'Trees') for name, plants in LISTS.items())


def cell_style(name, cell='', text='', para='', data=''):
    return (f'<style:style style:name="{name}" style:family="table-cell" style:parent-style-name="Default"{data}><style:table-cell-properties style:vertical-align="middle" {cell}/>'
            f'<style:paragraph-properties {para}/><style:text-properties {text}/></style:style>')


line = 'fo:border="0.5pt solid #b0b7bc"'
automatic = (
    '<style:style style:name="Sheet" style:family="table" style:master-page-name="Default"><style:table-properties table:display="true"/></style:style>'
    + ''.join(f'<style:style style:name="Col{c}" style:family="table-column"><style:table-column-properties style:column-width="{w}cm"/></style:style>' for c, w in WIDTHS.items())
    + ''.join(f'<style:style style:name="{n}" style:family="table-row"><style:table-row-properties style:row-height="{h}cm" style:use-optimal-row-height="false"/></style:style>' for n, h in HEIGHTS.items())
    + '<number:number-style style:name="Number"><number:number number:decimal-places="0" number:min-decimal-places="0" number:min-integer-digits="1" number:grouping="true"/></number:number-style>'
    + cell_style('Text') + cell_style('Title', '', 'fo:font-size="16pt" fo:font-weight="bold" fo:color="#3b6b1e"')
    + cell_style('Head', f'{line} fo:background-color="#3b6b1e"', 'fo:font-weight="bold" fo:color="#ffffff"')
    + cell_style('Cell', line) + cell_style('Num', line, data=' style:data-style-name="Number"')
    + cell_style('Sum', f'{line} fo:background-color="#e8edf0"', 'fo:font-weight="bold"', data=' style:data-style-name="Number"'))
styles = (
    FONTS + '<office:styles><style:default-style style:family="table-cell"><style:text-properties style:font-name="Liberation Sans" fo:font-size="10pt" fo:language="en" fo:country="GB"/></style:default-style>'
    '<style:style style:name="Default" style:family="table-cell"/></office:styles><office:automatic-styles><style:page-layout style:name="Page">'
    '<style:page-layout-properties fo:page-width="21cm" fo:page-height="29.7cm" fo:margin="2cm" style:print-orientation="portrait"/>'
    '<style:header-style/><style:footer-style/></style:page-layout></office:automatic-styles>'
    '<office:master-styles><style:master-page style:name="Default" style:page-layout-name="Page"/></office:master-styles>')
save(target('ods'), odf('spreadsheet', 'Price list of the plant nursery', automatic, body, styles))
