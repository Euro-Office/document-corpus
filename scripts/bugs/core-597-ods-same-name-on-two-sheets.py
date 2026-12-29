#!/usr/bin/env python3
"""Quotes of a craftsman (ODS): every sheet has its own HourlyRate, and the workbook has one too."""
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


HEIGHTS, WIDTHS = {'Row': 0.6}, {'A': 7, 'B': 3, 'C': 3.5}


def names(sheet, cell):
    """The name HourlyRate. Inside a sheet it belongs to that sheet, otherwise to the workbook"""
    return (f'<table:named-expressions><table:named-range table:name="HourlyRate" table:base-cell-address="${sheet}.$A$1" '
            f'table:cell-range-address="${sheet}.{cell}"/></table:named-expressions>')


def quote(name, rate, work):
    rows = row(cell(f'Quote: {name.lower()}', 'Title')) + row(cell()) + row(cell('Hourly rate in euros', 'Cell'), cell(rate, 'Num')) + row(cell())
    rows += row(*(cell(t, 'Head') for t in ('Work', 'Hours', 'Price in euros')))
    for n, (what, hours) in enumerate(work, 6):
        rows += row(cell(what, 'Cell'), cell(hours, 'Num'), cell(hours * rate, 'Num', f'[.B{n}]*HourlyRate'))
    last = len(work) + 5
    rows += row(cell('Total', 'Sum'), cell(sum(h for _, h in work), 'Sum', f'SUM([.B6:.B{last}])'), cell(sum(h for _, h in work) * rate, 'Sum', f'SUM([.C6:.C{last}])'))
    return table(name, 'ABC', rows + names(name, '$B$3'))


rates = (row(cell('Rates 2026', 'Title')) + row(cell()) + row(cell('Standard hourly rate in euros', 'Cell'), cell(45, 'Num'))
         + row(cell('10 hours at the standard rate', 'Cell'), cell(450, 'Num', '10*HourlyRate')))
body = (table('Rates', 'ABC', rates)
        + quote('Painting', 52, [('Cover floor and furniture', 2), ('Fill holes, sand walls', 4), ('Paint walls twice', 9), ('Paint ceiling', 3)])
        + quote('Tiling', 60, [('Remove old tiles', 6), ('Level the floor', 3), ('Lay floor tiles', 8), ('Grout and seal', 4)])
        + names('Rates', '$B$3'))


def cell_style(name, cell='', text='', para='', data=''):
    return (f'<style:style style:name="{name}" style:family="table-cell" style:parent-style-name="Default"{data}><style:table-cell-properties style:vertical-align="middle" {cell}/>'
            f'<style:paragraph-properties {para}/><style:text-properties {text}/></style:style>')


line = 'fo:border="0.5pt solid #b0b7bc"'
automatic = (
    '<style:style style:name="Sheet" style:family="table" style:master-page-name="Default"><style:table-properties table:display="true"/></style:style>'
    + ''.join(f'<style:style style:name="Col{c}" style:family="table-column"><style:table-column-properties style:column-width="{w}cm"/></style:style>' for c, w in WIDTHS.items())
    + ''.join(f'<style:style style:name="{n}" style:family="table-row"><style:table-row-properties style:row-height="{h}cm" style:use-optimal-row-height="false"/></style:style>' for n, h in HEIGHTS.items())
    + '<number:number-style style:name="Number"><number:number number:decimal-places="0" number:min-decimal-places="0" number:min-integer-digits="1" number:grouping="true"/></number:number-style>'
    + cell_style('Text') + cell_style('Title', '', 'fo:font-size="16pt" fo:font-weight="bold" fo:color="#5a4a8a"')
    + cell_style('Head', f'{line} fo:background-color="#5a4a8a"', 'fo:font-weight="bold" fo:color="#ffffff"')
    + cell_style('Cell', line) + cell_style('Num', line, data=' style:data-style-name="Number"')
    + cell_style('Sum', f'{line} fo:background-color="#e8edf0"', 'fo:font-weight="bold"', data=' style:data-style-name="Number"'))
styles = (
    FONTS + '<office:styles><style:default-style style:family="table-cell"><style:text-properties style:font-name="Liberation Sans" fo:font-size="10pt" fo:language="en" fo:country="GB"/></style:default-style>'
    '<style:style style:name="Default" style:family="table-cell"/></office:styles><office:automatic-styles><style:page-layout style:name="Page">'
    '<style:page-layout-properties fo:page-width="21cm" fo:page-height="29.7cm" fo:margin="2cm" style:print-orientation="portrait"/>'
    '<style:header-style/><style:footer-style/></style:page-layout></office:automatic-styles>'
    '<office:master-styles><style:master-page style:name="Default" style:page-layout-name="Page"/></office:master-styles>')
save(target('ods'), odf('spreadsheet', 'Quotes for a bathroom', automatic, body, styles))
