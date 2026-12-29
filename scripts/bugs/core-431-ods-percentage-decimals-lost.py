#!/usr/bin/env python3
"""Comparison of savings accounts (ODS), percentages with one and three decimals."""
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


HEIGHTS, WIDTHS = {'Row': 0.6}, {'A': 5, 'B': 3.2, 'C': 3, 'D': 3.5}
OFFERS = (('Example Bank Basic', 0.024, 0.00099, 0), ('Example Bank Plus', 0.0265, 0.00125, 500), ('Sample Savings', 0.021, 0.00045, 0), ('Demo Direct', 0.028, 0.0015, 2500))


def percent(value, digits):
    return f'<table:table-cell table:style-name="Percent{digits}" office:value-type="percentage" office:value="{value}"><text:p>{value:.{digits}%}</text:p></table:table-cell>'


rows = (row(cell('Savings accounts compared', 'Title')) + row(cell('As of January 2026')) + row(cell())
        + row(*(cell(t, 'Head') for t in ('Account', 'Interest per year', 'Fee per year', 'Minimum in euros'))))
rows += ''.join(row(cell(name, 'Cell'), percent(rate, 1), percent(fee, 3), cell(least, 'Num')) for name, rate, fee, least in OFFERS)
body = table('Accounts', 'ABCD', rows)


def cell_style(name, cell='', text='', para='', data=''):
    return (f'<style:style style:name="{name}" style:family="table-cell" style:parent-style-name="Default"{data}><style:table-cell-properties style:vertical-align="middle" {cell}/>'
            f'<style:paragraph-properties {para}/><style:text-properties {text}/></style:style>')


line = 'fo:border="0.5pt solid #b0b7bc"'
automatic = (
    '<style:style style:name="Sheet" style:family="table" style:master-page-name="Default"><style:table-properties table:display="true"/></style:style>'
    + ''.join(f'<style:style style:name="Col{c}" style:family="table-column"><style:table-column-properties style:column-width="{w}cm"/></style:style>' for c, w in WIDTHS.items())
    + ''.join(f'<style:style style:name="{n}" style:family="table-row"><style:table-row-properties style:row-height="{h}cm" style:use-optimal-row-height="false"/></style:style>' for n, h in HEIGHTS.items())
    + '<number:number-style style:name="Number"><number:number number:decimal-places="0" number:min-decimal-places="0" number:min-integer-digits="1" number:grouping="true"/></number:number-style>'
    + '<number:percentage-style style:name="OneDecimal"><number:number number:decimal-places="1" number:min-decimal-places="1" number:min-integer-digits="1"/><number:text>%</number:text></number:percentage-style>'
    '<number:percentage-style style:name="ThreeDecimals"><number:number number:decimal-places="3" number:min-decimal-places="3" number:min-integer-digits="1"/><number:text>%</number:text></number:percentage-style>'
    + cell_style('Text') + cell_style('Title', '', 'fo:font-size="16pt" fo:font-weight="bold" fo:color="#1f6b5a"')
    + cell_style('Head', f'{line} fo:background-color="#1f6b5a"', 'fo:font-weight="bold" fo:color="#ffffff"')
    + cell_style('Cell', line) + cell_style('Num', line, data=' style:data-style-name="Number"')
    + cell_style('Percent1', line, data=' style:data-style-name="OneDecimal"') + cell_style('Percent3', line, data=' style:data-style-name="ThreeDecimals"'))
styles = (
    FONTS + '<office:styles><style:default-style style:family="table-cell"><style:text-properties style:font-name="Liberation Sans" fo:font-size="10pt" fo:language="en" fo:country="GB"/></style:default-style>'
    '<style:style style:name="Default" style:family="table-cell"/></office:styles><office:automatic-styles><style:page-layout style:name="Page">'
    '<style:page-layout-properties fo:page-width="21cm" fo:page-height="29.7cm" fo:margin="2cm" style:print-orientation="portrait"/>'
    '<style:header-style/><style:footer-style/></style:page-layout></office:automatic-styles>'
    '<office:master-styles><style:master-page style:name="Default" style:page-layout-name="Page"/></office:master-styles>')
save(target('ods'), odf('spreadsheet', 'Savings accounts', automatic, body, styles))
