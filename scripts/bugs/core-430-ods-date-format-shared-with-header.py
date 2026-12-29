#!/usr/bin/env python3
"""Maintenance plan (ODS): the page header and the cells use the same date format, which is stored with the header."""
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


HEIGHTS, WIDTHS = {'Row': 0.6}, {'A': 5, 'B': 3.5, 'C': 3.5, 'D': 2.5}
JOBS = (('Lift', '2025-02-11', '2026-02-10', 'Dan'), ('Fire extinguishers', '2024-03-18', '2026-03-17', 'Alice'), ('Roof gutters', '2025-10-30', '2026-04-14', 'Bob'),
        ('Emergency lights', '2025-11-05', '2026-05-06', 'Carol'), ('Heating', '2025-09-22', '2026-09-21', 'Dan'))


def date(value):
    """The style DayMonthYear is not in this part of the file, see styles below"""
    return f'<table:table-cell table:style-name="Date" office:value-type="date" office:date-value="{value}"><text:p>{value[8:]}/{value[5:7]}/{value[:4]}</text:p></table:table-cell>'


rows = row(cell('Maintenance plan, 12 Example Road', 'Title')) + row(cell()) + row(*(cell(t, 'Head') for t in ('What', 'Last check', 'Next check', 'Who')))
rows += ''.join(row(cell(what, 'Cell'), date(last), date(following), cell(who, 'Cell')) for what, last, following, who in JOBS)
body = table('Maintenance', 'ABCD', rows)


def cell_style(name, cell='', text='', para='', data=''):
    return (f'<style:style style:name="{name}" style:family="table-cell" style:parent-style-name="Default"{data}><style:table-cell-properties style:vertical-align="middle" {cell}/>'
            f'<style:paragraph-properties {para}/><style:text-properties {text}/></style:style>')


line = 'fo:border="0.5pt solid #b0b7bc"'
automatic = (
    '<style:style style:name="Sheet" style:family="table" style:master-page-name="Default"><style:table-properties table:display="true"/></style:style>'
    + ''.join(f'<style:style style:name="Col{c}" style:family="table-column"><style:table-column-properties style:column-width="{w}cm"/></style:style>' for c, w in WIDTHS.items())
    + ''.join(f'<style:style style:name="{n}" style:family="table-row"><style:table-row-properties style:row-height="{h}cm" style:use-optimal-row-height="false"/></style:style>' for n, h in HEIGHTS.items())
    + cell_style('Text') + cell_style('Title', '', 'fo:font-size="16pt" fo:font-weight="bold" fo:color="#6b5a1f"')
    + cell_style('Head', f'{line} fo:background-color="#6b5a1f"', 'fo:font-weight="bold" fo:color="#ffffff"')
    + cell_style('Cell', line) + cell_style('Date', line, data=' style:data-style-name="DayMonthYear"'))
styles = (
    FONTS + '<office:styles><style:default-style style:family="table-cell"><style:text-properties style:font-name="Liberation Sans" fo:font-size="10pt" fo:language="en" fo:country="GB"/></style:default-style>'
    '<style:style style:name="Default" style:family="table-cell"/></office:styles><office:automatic-styles>'
    # LibreOffice writes a number format here, and only here, when a header or footer uses it as well
    '<number:date-style style:name="DayMonthYear"><number:day number:style="long"/><number:text>/</number:text><number:month number:style="long"/><number:text>/</number:text>'
    '<number:year number:style="long"/></number:date-style>'
    '<style:page-layout style:name="Page">'
    '<style:page-layout-properties fo:page-width="21cm" fo:page-height="29.7cm" fo:margin="2cm" style:print-orientation="portrait"/>'
    '<style:header-style><style:header-footer-properties fo:min-height="0.8cm" fo:margin-bottom="0.4cm"/></style:header-style>'
    '<style:footer-style><style:header-footer-properties fo:min-height="0.8cm" fo:margin-top="0.4cm"/></style:footer-style></style:page-layout></office:automatic-styles>'
    '<office:master-styles><style:master-page style:name="Default" style:page-layout-name="Page"><style:header><text:p>Printed on <text:date style:data-style-name="DayMonthYear" text:date-value="2026-01-15">15/01/2026</text:date></text:p></style:header>'
    '</style:master-page></office:master-styles>')
save(target('ods'), odf('spreadsheet', 'Maintenance plan', automatic, body, styles))
