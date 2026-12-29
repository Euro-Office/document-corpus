#!/usr/bin/env python3
"""Loan register (ODS), the date format has a second part for text, as in files that started in Excel."""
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


HEIGHTS, WIDTHS = {'Row': 0.6}, {'A': 4.5, 'B': 4, 'C': 3, 'D': 3}
LOANS = (('Projector', 'Alice Example', '2026-01-05', '2026-01-09'), ('Camera', 'Bob Sample', '2026-01-07', 'open'), ('Microphone set', 'Carol Tester', '2025-12-16', '2026-01-08'),
         ('Laptop 3', 'Dan Demo', '2026-01-12', 'open'), ('Tripod', 'Bob Sample', '2026-01-07', '2026-01-13'))


def date(value):
    """A date, or a word such as "open", in a cell with the format yyyy.mm.dd;@"""
    if not value[0].isdigit():
        return cell(value, 'Date')
    return f'<table:table-cell table:style-name="Date" office:value-type="date" office:date-value="{value}"><text:p>{value.replace("-", ".")}</text:p></table:table-cell>'


rows = row(cell('Loan register, media room', 'Title')) + row(cell()) + row(*(cell(t, 'Head') for t in ('Device', 'Borrowed by', 'From', 'Returned')))
rows += ''.join(row(cell(what, 'Cell'), cell(who, 'Cell'), date(start), date(end)) for what, who, start, end in LOANS)
body = table('Loans', 'ABCD', rows)


def cell_style(name, cell='', text='', para='', data=''):
    return (f'<style:style style:name="{name}" style:family="table-cell" style:parent-style-name="Default"{data}><style:table-cell-properties style:vertical-align="middle" {cell}/>'
            f'<style:paragraph-properties {para}/><style:text-properties {text}/></style:style>')


line = 'fo:border="0.5pt solid #b0b7bc"'
automatic = (
    '<style:style style:name="Sheet" style:family="table" style:master-page-name="Default"><style:table-properties table:display="true"/></style:style>'
    + ''.join(f'<style:style style:name="Col{c}" style:family="table-column"><style:table-column-properties style:column-width="{w}cm"/></style:style>' for c, w in WIDTHS.items())
    + ''.join(f'<style:style style:name="{n}" style:family="table-row"><style:table-row-properties style:row-height="{h}cm" style:use-optimal-row-height="false"/></style:style>' for n, h in HEIGHTS.items())
    # yyyy.mm.dd for all numbers, @ for text
    + '<number:date-style style:name="DatePart" style:volatile="true"><number:year number:style="long"/><number:text>.</number:text><number:month number:style="long"/><number:text>.</number:text>'
    '<number:day number:style="long"/></number:date-style><number:text-style style:name="DateOrText"><number:text-content/>'
    '<style:map style:condition="value()&lt;=1.79769313486232E+308" style:apply-style-name="DatePart"/></number:text-style>'
    + cell_style('Text') + cell_style('Title', '', 'fo:font-size="16pt" fo:font-weight="bold" fo:color="#7a2f4a"')
    + cell_style('Head', f'{line} fo:background-color="#7a2f4a"', 'fo:font-weight="bold" fo:color="#ffffff"')
    + cell_style('Cell', line) + cell_style('Date', line, data=' style:data-style-name="DateOrText"'))
styles = (
    FONTS + '<office:styles><style:default-style style:family="table-cell"><style:text-properties style:font-name="Liberation Sans" fo:font-size="10pt" fo:language="en" fo:country="GB"/></style:default-style>'
    '<style:style style:name="Default" style:family="table-cell"/></office:styles><office:automatic-styles><style:page-layout style:name="Page">'
    '<style:page-layout-properties fo:page-width="21cm" fo:page-height="29.7cm" fo:margin="2cm" style:print-orientation="portrait"/>'
    '<style:header-style/><style:footer-style/></style:page-layout></office:automatic-styles>'
    '<office:master-styles><style:master-page style:name="Default" style:page-layout-name="Page"/></office:master-styles>')
save(target('ods'), odf('spreadsheet', 'Loan register', automatic, body, styles))
