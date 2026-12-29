#!/usr/bin/env python3
"""Time sheet (ODS): the times are stored as date and time, the shares as plain numbers."""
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


HEIGHTS, WIDTHS = {'Row': 0.6}, {'A': 3, 'B': 2.5, 'C': 2.5, 'D': 4, 'E': 3.2}
DAYS = (('Monday', '08:30', '16:45', 'Stocktaking', 0.4), ('Tuesday', '09:00', '17:15', 'Customer service', 1), ('Wednesday', '08:15', '12:30', 'Stocktaking', 0.75),
        ('Thursday', '10:00', '18:30', 'Training', 0.25), ('Friday', '08:30', '15:00', 'Customer service', 0.5))


def time(day, clock):
    """Date and time in a cell that shows only the time"""
    return (f'<table:table-cell table:style-name="Time" office:value-type="date" office:date-value="2026-01-{day}T{clock}:00"><text:p>{clock}</text:p></table:table-cell>')


def share(value):
    """A plain number in a cell with a percentage format"""
    return f'<table:table-cell table:style-name="Percent" office:value-type="float" office:value="{value}"><text:p>{value:.0%}</text:p></table:table-cell>'


rows = (row(cell('Time sheet, week 3', 'Title')) + row(cell('Employee: Bob Example')) + row(cell())
        + row(*(cell(t, 'Head') for t in ('Day', 'Start', 'End', 'Main task', 'Share of the day'))))
rows += ''.join(row(cell(day, 'Cell'), time(n, start), time(n, end), cell(task, 'Cell'), share(part)) for n, (day, start, end, task, part) in enumerate(DAYS, 12))
body = table('Week 3', 'ABCDE', rows)


def cell_style(name, cell='', text='', para='', data=''):
    return (f'<style:style style:name="{name}" style:family="table-cell" style:parent-style-name="Default"{data}><style:table-cell-properties style:vertical-align="middle" {cell}/>'
            f'<style:paragraph-properties {para}/><style:text-properties {text}/></style:style>')


line = 'fo:border="0.5pt solid #b0b7bc"'
automatic = (
    '<style:style style:name="Sheet" style:family="table" style:master-page-name="Default"><style:table-properties table:display="true"/></style:style>'
    + ''.join(f'<style:style style:name="Col{c}" style:family="table-column"><style:table-column-properties style:column-width="{w}cm"/></style:style>' for c, w in WIDTHS.items())
    + ''.join(f'<style:style style:name="{n}" style:family="table-row"><style:table-row-properties style:row-height="{h}cm" style:use-optimal-row-height="false"/></style:style>' for n, h in HEIGHTS.items())
    + '<number:time-style style:name="Clock"><number:hours number:style="long"/><number:text>:</number:text><number:minutes number:style="long"/></number:time-style>'
    '<number:percentage-style style:name="Share"><number:number number:decimal-places="0" number:min-decimal-places="0" number:min-integer-digits="1"/><number:text>%</number:text></number:percentage-style>'
    + cell_style('Text') + cell_style('Title', '', 'fo:font-size="16pt" fo:font-weight="bold" fo:color="#2f5f8a"')
    + cell_style('Head', f'{line} fo:background-color="#2f5f8a"', 'fo:font-weight="bold" fo:color="#ffffff"')
    + cell_style('Cell', line)
    + cell_style('Time', line, data=' style:data-style-name="Clock"') + cell_style('Percent', line, data=' style:data-style-name="Share"'))
styles = (
    FONTS + '<office:styles><style:default-style style:family="table-cell"><style:text-properties style:font-name="Liberation Sans" fo:font-size="10pt" fo:language="en" fo:country="GB"/></style:default-style>'
    '<style:style style:name="Default" style:family="table-cell"/></office:styles><office:automatic-styles><style:page-layout style:name="Page">'
    '<style:page-layout-properties fo:page-width="21cm" fo:page-height="29.7cm" fo:margin="2cm" style:print-orientation="portrait"/>'
    '<style:header-style/><style:footer-style/></style:page-layout></office:automatic-styles>'
    '<office:master-styles><style:master-page style:name="Default" style:page-layout-name="Page"/></office:master-styles>')
save(target('ods'), odf('spreadsheet', 'Time sheet', automatic, body, styles))
