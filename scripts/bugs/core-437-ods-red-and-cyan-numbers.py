#!/usr/bin/env python3
"""Budget of a street festival (ODS): the number format shows overspending in red and the total in cyan."""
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


HEIGHTS, WIDTHS = {'Row': 0.6}, {'A': 6, 'B': 3, 'C': 3, 'D': 3.5}
ITEMS = (('Stage and sound', 4200, 4650), ('Bands', 3500, 3300), ('Advertising', 900, 640), ('Insurance', 600, 615), ('Cleaning', 1100, 1480), ('Toilets', 1300, 1250))
planned, spent = sum(i[1] for i in ITEMS), sum(i[2] for i in ITEMS)

rows = row(cell('Street festival 2025: budget in euros', 'Title')) + row(cell()) + row(*(cell(t, 'Head') for t in ('Item', 'Planned', 'Spent', 'Left')))
rows += ''.join(row(cell(name, 'Cell'), cell(plan, 'Num'), cell(cost, 'Num'), cell(plan - cost, 'Left', f'[.B{n}]-[.C{n}]')) for n, (name, plan, cost) in enumerate(ITEMS, 4))
rows += row(cell('Total', 'Total'), cell(planned, 'Total', 'SUM([.B4:.B9])'), cell(spent, 'Total', 'SUM([.C4:.C9])'), cell(planned - spent, 'Total', '[.B10]-[.C10]'))
body = table('Budget', 'ABCD', rows)


def cell_style(name, cell='', text='', para='', data=''):
    return (f'<style:style style:name="{name}" style:family="table-cell" style:parent-style-name="Default"{data}><style:table-cell-properties style:vertical-align="middle" {cell}/>'
            f'<style:paragraph-properties {para}/><style:text-properties {text}/></style:style>')


line = 'fo:border="0.5pt solid #b0b7bc"'
automatic = (
    '<style:style style:name="Sheet" style:family="table" style:master-page-name="Default"><style:table-properties table:display="true"/></style:style>'
    + ''.join(f'<style:style style:name="Col{c}" style:family="table-column"><style:table-column-properties style:column-width="{w}cm"/></style:style>' for c, w in WIDTHS.items())
    + ''.join(f'<style:style style:name="{n}" style:family="table-row"><style:table-row-properties style:row-height="{h}cm" style:use-optimal-row-height="false"/></style:style>' for n, h in HEIGHTS.items())
    + '<number:number-style style:name="Number"><number:number number:decimal-places="0" number:min-decimal-places="0" number:min-integer-digits="1" number:grouping="true"/></number:number-style>'
    # Below zero: red, with a minus sign
    '<number:number-style style:name="Red" style:volatile="true"><style:text-properties fo:color="#ff0000"/><number:text>-</number:text>'
    '<number:number number:decimal-places="0" number:min-decimal-places="0" number:min-integer-digits="1" number:grouping="true"/></number:number-style>'
    '<number:number-style style:name="RedBelowZero"><number:number number:decimal-places="0" number:min-decimal-places="0" number:min-integer-digits="1" number:grouping="true"/>'
    '<style:map style:condition="value()&lt;0" style:apply-style-name="Red"/></number:number-style>'
    '<number:number-style style:name="Cyan"><style:text-properties fo:color="#00ffff"/><number:number number:decimal-places="0" number:min-decimal-places="0" number:min-integer-digits="1" number:grouping="true"/></number:number-style>'
    + cell_style('Text') + cell_style('Title', '', 'fo:font-size="16pt" fo:font-weight="bold" fo:color="#33475b"')
    + cell_style('Head', f'{line} fo:background-color="#33475b"', 'fo:font-weight="bold" fo:color="#ffffff"')
    + cell_style('Cell', line) + cell_style('Num', line, data=' style:data-style-name="Number"') + cell_style('Left', line, data=' style:data-style-name="RedBelowZero"')
    + cell_style('Total', f'{line} fo:background-color="#1c2733"', 'fo:font-weight="bold" fo:color="#ffffff"', data=' style:data-style-name="Cyan"'))
styles = (
    FONTS + '<office:styles><style:default-style style:family="table-cell"><style:text-properties style:font-name="Liberation Sans" fo:font-size="10pt" fo:language="en" fo:country="GB"/></style:default-style>'
    '<style:style style:name="Default" style:family="table-cell"/></office:styles><office:automatic-styles><style:page-layout style:name="Page">'
    '<style:page-layout-properties fo:page-width="21cm" fo:page-height="29.7cm" fo:margin="2cm" style:print-orientation="portrait"/>'
    '<style:header-style/><style:footer-style/></style:page-layout></office:automatic-styles>'
    '<office:master-styles><style:master-page style:name="Default" style:page-layout-name="Page"/></office:master-styles>')
save(target('ods'), odf('spreadsheet', 'Festival budget', automatic, body, styles))
