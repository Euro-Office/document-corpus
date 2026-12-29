#!/usr/bin/env python3
"""Task lists of three teams (ODS), each sheet tab has its own colour."""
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


HEIGHTS, WIDTHS = {'Row': 0.6}, {'A': 8, 'B': 3.5, 'C': 3.5}
TEAMS = {'Garden': ('#2e8b57', ('Trim the hedge', 'Repair the greenhouse door', 'Order seeds', 'Clean the pond')),
         'Kitchen': ('#d2691e', ('Service the dishwasher', 'Check the stock of cups', 'New menu board')),
         'Events': ('#6a5acd', ('Book the band for June', 'Print flyers', 'Find helpers for the bar', 'Rent 12 tables'))}

body = ''
for team, (_, tasks) in TEAMS.items():
    rows = row(cell(f'{team} team: tasks', 'Title')) + row(cell()) + row(*(cell(t, 'Head') for t in ('Task', 'Who', 'Until')))
    rows += ''.join(row(cell(task, 'Cell'), cell(('Alice', 'Bob', 'Carol')[n % 3], 'Cell'), cell(('30 January', '13 February', '27 February')[n * 2 % 3], 'Cell')) for n, task in enumerate(tasks))
    body += table(team, 'ABC', rows, style=team)


def cell_style(name, cell='', text='', para='', data=''):
    return (f'<style:style style:name="{name}" style:family="table-cell" style:parent-style-name="Default"{data}><style:table-cell-properties style:vertical-align="middle" {cell}/>'
            f'<style:paragraph-properties {para}/><style:text-properties {text}/></style:style>')


line = 'fo:border="0.5pt solid #b0b7bc"'
automatic = (
    # table:tab-color is the attribute of ODF 1.3
    ''.join(f'<style:style style:name="{team}" style:family="table" style:master-page-name="Default"><style:table-properties table:display="true" table:tab-color="{colour}"/></style:style>'
            for team, (colour, _) in TEAMS.items())
    + ''.join(f'<style:style style:name="Col{c}" style:family="table-column"><style:table-column-properties style:column-width="{w}cm"/></style:style>' for c, w in WIDTHS.items())
    + ''.join(f'<style:style style:name="{n}" style:family="table-row"><style:table-row-properties style:row-height="{h}cm" style:use-optimal-row-height="false"/></style:style>' for n, h in HEIGHTS.items())
    + cell_style('Text') + cell_style('Title', '', 'fo:font-size="16pt" fo:font-weight="bold" fo:color="#33475b"')
    + cell_style('Head', f'{line} fo:background-color="#33475b"', 'fo:font-weight="bold" fo:color="#ffffff"')
    + cell_style('Cell', line))
styles = (
    FONTS + '<office:styles><style:default-style style:family="table-cell"><style:text-properties style:font-name="Liberation Sans" fo:font-size="10pt" fo:language="en" fo:country="GB"/></style:default-style>'
    '<style:style style:name="Default" style:family="table-cell"/></office:styles><office:automatic-styles><style:page-layout style:name="Page">'
    '<style:page-layout-properties fo:page-width="21cm" fo:page-height="29.7cm" fo:margin="2cm" style:print-orientation="portrait"/>'
    '<style:header-style/><style:footer-style/></style:page-layout></office:automatic-styles>'
    '<office:master-styles><style:master-page style:name="Default" style:page-layout-name="Page"/></office:master-styles>')
save(target('ods'), odf('spreadsheet', 'Task lists', automatic, body, styles))
