#!/usr/bin/env python3
"""Delivery plan (ODS) that uses WORKDAY.INTL, XLOOKUP, IFS and TEXTJOIN, stored under the names that LibreOffice writes."""
import datetime
from office import FONTS, escape, odf, save, target

PORTRAIT = 'fo:page-width="21cm" fo:page-height="29.7cm" fo:margin="2cm" style:print-orientation="portrait"'
COLOUR, WIDTHS, HEIGHTS = '#7a4b12', [2, 2.4, 2.2, 2.4, 2, 2.4, 2], {'Row': 0.6}
ORDERS = [('A-101', datetime.date(2026, 2, 2), 3, 'N'), ('A-102', datetime.date(2026, 2, 4), 5, 'S'), ('A-103', datetime.date(2026, 2, 5), 1, 'W'), ('A-104', datetime.date(2026, 2, 6), 10, 'N'),
          ('A-105', datetime.date(2026, 2, 9), 2, 'E'), ('A-106', datetime.date(2026, 2, 11), 7, 'S')]
AREAS = [('N', 'Alice'), ('E', 'Bob'), ('S', 'Carol'), ('W', 'Dan')]
QUOTE = {'"': '&quot;'}


def cell(value=None, style='Text', formula='', shown=None, attrs='', more=''):
    """One cell. shown: the displayed text when it is not simply the value, more: markup after the text, such as a picture"""
    attrs += f' table:formula="{escape(formula, QUOTE)}"' if formula else ''
    if value is None:
        return f'<table:table-cell table:style-name="{style}"{attrs}>{more}</table:table-cell>'
    if isinstance(value, str):
        kind = 'office:value-type="string"'
    elif isinstance(value, datetime.date):
        kind, shown = f'office:value-type="date" office:date-value="{value}"', f'{value:%d/%m/%Y}'
    else:
        kind = f'office:value-type="float" office:value="{value}"'
    text = escape(shown or (value if isinstance(value, str) else f'{value:,}'))
    return f'<table:table-cell table:style-name="{style}"{attrs} {kind}><text:p>{text}</text:p>{more}</table:table-cell>'


def row(*cells, style='Row', attrs=''):
    return f'<table:table-row table:style-name="{style}"{attrs}>' + ''.join(cells or [cell()]) + '</table:table-row>'


def table(name, rows, attrs=''):
    """A sheet with one column per entry in WIDTHS"""
    return (f'<table:table table:name="{escape(name)}" table:style-name="Sheet"{attrs}>'
            + ''.join(f'<table:table-column table:style-name="Col{n}"/>' for n in range(len(WIDTHS))) + rows + '</table:table>')


def cell_style(name, cell='', text='', para='', data=''):
    return (f'<style:style style:name="{name}" style:family="table-cell" style:parent-style-name="Default"{data}><style:table-cell-properties style:vertical-align="middle" {cell}/>'
            f'<style:paragraph-properties {para}/><style:text-properties {text}/></style:style>')


def automatic(more=''):
    line = 'fo:border="0.5pt solid #b0b7bc"'
    return (
        '<style:style style:name="Sheet" style:family="table" style:master-page-name="Default"><style:table-properties table:display="true"/></style:style>'
        + ''.join(f'<style:style style:name="Col{n}" style:family="table-column"><style:table-column-properties style:column-width="{w}cm"/></style:style>' for n, w in enumerate(WIDTHS))
        + ''.join(f'<style:style style:name="{n}" style:family="table-row"><style:table-row-properties style:row-height="{h}cm" style:use-optimal-row-height="false"/></style:style>' for n, h in HEIGHTS.items())
        + '<number:number-style style:name="Number"><number:number number:decimal-places="0" number:min-decimal-places="0" number:min-integer-digits="1" number:grouping="true"/></number:number-style>'
        '<number:date-style style:name="Date"><number:day number:style="long"/><number:text>/</number:text><number:month number:style="long"/><number:text>/</number:text><number:year number:style="long"/></number:date-style>'
        + cell_style('Text') + cell_style('Title', '', f'fo:font-size="16pt" fo:font-weight="bold" fo:color="{COLOUR}"')
        + cell_style('Head', f'{line} fo:background-color="{COLOUR}"', 'fo:font-weight="bold" fo:color="#ffffff"')
        + cell_style('Cell', f'{line} fo:wrap-option="wrap"') + cell_style('Num', line, data=' style:data-style-name="Number"') + cell_style('Date', line, data=' style:data-style-name="Date"')
        + cell_style('Sum', f'{line} fo:background-color="#e8edf0"', 'fo:font-weight="bold"', data=' style:data-style-name="Number"') + more)


def styles(page=PORTRAIT, header='<style:header-style/>', footer='<style:footer-style/>', master='', size='fo:font-size="10pt"'):
    """Default cell style, one page style. header and footer: their layout, master: their content"""
    return (
        FONTS + f'<office:styles><style:default-style style:family="table-cell"><style:text-properties style:font-name="Liberation Sans" {size} fo:language="en" fo:country="GB"/></style:default-style>'
        '<style:style style:name="Default" style:family="table-cell"/></office:styles>'
        f'<office:automatic-styles><style:page-layout style:name="Page"><style:page-layout-properties {page}/>{header}{footer}</style:page-layout></office:automatic-styles>'
        f'<office:master-styles><style:master-page style:name="Default" style:page-layout-name="Page">{master}</style:master-page></office:master-styles>')


def workday(day, count):
    while count:
        day += datetime.timedelta(1)
        count -= day.weekday() < 5
    return day


rows = row(cell('Delivery plan, February 2026', 'Title')) + row(cell('Delivery dates count working days only, Saturday and Sunday are free.')) + row()
rows += row(*(cell(t, 'Head') for t in ('Order', 'Ordered on', 'Work days', 'Delivery on', 'Area', 'Driver', 'Speed')))
for r, (order, day, count, area) in enumerate(ORDERS, 5):
    speed = 'express' if count < 3 else 'normal' if count < 7 else 'slow'
    rows += row(cell(order, 'Cell'), cell(day, 'Date'), cell(count, 'Num'), cell(workday(day, count), 'Date', f'of:=COM.MICROSOFT.WORKDAY.INTL([.B{r}];[.C{r}];1)'), cell(area, 'Cell'),
                cell(dict(AREAS)[area], 'Cell', f'of:=COM.MICROSOFT.XLOOKUP([.E{r}];[.$A$14:.$A$17];[.$B$14:.$B$17])'),
                cell(speed, 'Cell', f'of:=COM.MICROSOFT.IFS([.C{r}]<3;"express";[.C{r}]<7;"normal";TRUE();"slow")'))
rows += row() + row(cell('Drivers')) + row(cell('Area', 'Head'), cell('Driver', 'Head')) + ''.join(row(cell(a, 'Cell'), cell(d, 'Cell')) for a, d in AREAS)
rows += row() + row(cell('On duty:'), cell(', '.join(d for _, d in AREAS), 'Text', 'of:=COM.MICROSOFT.TEXTJOIN(", ";TRUE();[.B14:.B17])'))
body = table('Deliveries', rows, ' xmlns:of="urn:oasis:names:tc:opendocument:xmlns:of:1.2"')
save(target('ods'), odf('spreadsheet', 'Delivery plan', automatic(), body, styles()))
