#!/usr/bin/env python3
"""Shopping list (ODS): the amounts have a column format without decimals, the changed cells have a style of their own."""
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


HEIGHTS, WIDTHS = {'Row': 0.6}, {'A': 4.5, 'B': 2.5, 'C': 2.5, 'D': 4}
FOOD = (('Flour', 3, 'kg', ''), ('Butter', 0.5, 'kg', 'was 1 kg'), ('Eggs', 30, 'pieces', ''), ('Milk', 6, 'litres', ''), ('Cream', 1.25, 'litres', 'was 2 litres'),
        ('Apples', 8, 'kg', ''), ('Cinnamon', 0.2, 'kg', 'was 0.1 kg'), ('Sugar', 2, 'kg', ''))


def amount(value):
    """Whole numbers have no style and take the one of the column. Changed cells are yellow, their style has no number format"""
    style = '' if isinstance(value, int) else ' table:style-name="Changed"'
    return f'<table:table-cell{style} office:value-type="float" office:value="{value}"><text:p>{value}</text:p></table:table-cell>'


rows = row(cell('Shopping list for the baking course', 'Title'), cell()) + row(cell('Changed amounts are yellow'), cell()) + row(*(cell(t, 'Head') for t in ('Item', 'Amount', 'Unit', 'Remarks')))
rows += ''.join(row(cell(name, 'Cell'), amount(value), cell(unit, 'Cell'), cell(remark, 'Cell')) for name, value, unit, remark in FOOD)
body = table('Shopping', 'ABCD', rows).replace('table:style-name="ColB"', 'table:style-name="ColB" table:default-cell-style-name="Whole"')


def cell_style(name, cell='', text='', para='', data=''):
    return (f'<style:style style:name="{name}" style:family="table-cell" style:parent-style-name="Default"{data}><style:table-cell-properties style:vertical-align="middle" {cell}/>'
            f'<style:paragraph-properties {para}/><style:text-properties {text}/></style:style>')


line = 'fo:border="0.5pt solid #b0b7bc"'
automatic = (
    '<style:style style:name="Sheet" style:family="table" style:master-page-name="Default"><style:table-properties table:display="true"/></style:style>'
    + ''.join(f'<style:style style:name="Col{c}" style:family="table-column"><style:table-column-properties style:column-width="{w}cm"/></style:style>' for c, w in WIDTHS.items())
    + ''.join(f'<style:style style:name="{n}" style:family="table-row"><style:table-row-properties style:row-height="{h}cm" style:use-optimal-row-height="false"/></style:style>' for n, h in HEIGHTS.items())
    + '<number:number-style style:name="Whole"><number:number number:decimal-places="0" number:min-decimal-places="0" number:min-integer-digits="1"/></number:number-style>'
    + cell_style('Text') + cell_style('Title', '', 'fo:font-size="16pt" fo:font-weight="bold" fo:color="#8a3a5a"')
    + cell_style('Head', f'{line} fo:background-color="#8a3a5a"', 'fo:font-weight="bold" fo:color="#ffffff"')
    + cell_style('Cell', line) + cell_style('Whole', line, data=' style:data-style-name="Whole"') + cell_style('Changed', f'{line} fo:background-color="#fff2b3"'))
styles = (
    FONTS + '<office:styles><style:default-style style:family="table-cell"><style:text-properties style:font-name="Liberation Sans" fo:font-size="10pt" fo:language="en" fo:country="GB"/></style:default-style>'
    '<style:style style:name="Default" style:family="table-cell"/></office:styles><office:automatic-styles><style:page-layout style:name="Page">'
    '<style:page-layout-properties fo:page-width="21cm" fo:page-height="29.7cm" fo:margin="2cm" style:print-orientation="portrait"/>'
    '<style:header-style/><style:footer-style/></style:page-layout></office:automatic-styles>'
    '<office:master-styles><style:master-page style:name="Default" style:page-layout-name="Page"/></office:master-styles>')
save(target('ods'), odf('spreadsheet', 'Shopping list', automatic, body, styles))
