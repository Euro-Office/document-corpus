#!/usr/bin/env python3
"""Heating costs (ODS): a note runs from the row before some hidden rows to a row after them."""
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


HEIGHTS, WIDTHS = {'Row': 0.6}, {'A': 3.5, 'B': 3, 'C': 3, 'D': 5.5}
MONTHS = ('January', 'February', 'March', 'April', 'May', 'June', 'July', 'August', 'September', 'October', 'November', 'December')
USED = (1450, 1320, 1080, 620, 210, 0, 0, 0, 190, 640, 1090, 1380)

# The note is held by D8 and ends in D16. Its height counts the hidden rows 9 to 12 as well
note = ('<draw:rect draw:z-index="0" draw:style-name="Note" table:end-cell-address="Heating.D16" table:end-x="5.2cm" table:end-y="0.3cm" '
        'svg:x="0.3cm" svg:y="0.1cm" svg:width="4.9cm" svg:height="5cm"><text:p>Heating off from</text:p><text:p>May to September</text:p></draw:rect>')
rows = row(cell('Heating costs 2025', 'Title')) + row(cell()) + row(*(cell(t, 'Head') for t in ('Month', 'Used in kWh', 'Costs in euros', 'Remarks')))
for n, (month, used) in enumerate(zip(MONTHS, USED)):
    remark = {0: cell('New boiler', 'Cell'), 1: cell('Meter read on 27 February', 'Cell'), 4: cell(None, 'Cell', inner=note)}.get(n, cell(None, 'Cell'))
    rows += row(cell(month, 'Cell'), cell(used, 'Num'), cell(used // 10, 'Num'), remark, attrs=' table:visibility="collapse"' if 5 <= n <= 8 else '')
rows += row(cell('Total', 'Sum'), cell(sum(USED), 'Sum', 'SUM([.B4:.B15])'), cell(sum(USED) // 10, 'Sum', 'SUM([.C4:.C15])'), cell(None, 'Sum'))
body = table('Heating', 'ABCD', rows)


def cell_style(name, cell='', text='', para='', data=''):
    return (f'<style:style style:name="{name}" style:family="table-cell" style:parent-style-name="Default"{data}><style:table-cell-properties style:vertical-align="middle" {cell}/>'
            f'<style:paragraph-properties {para}/><style:text-properties {text}/></style:style>')


line = 'fo:border="0.5pt solid #b0b7bc"'
automatic = (
    '<style:style style:name="Sheet" style:family="table" style:master-page-name="Default"><style:table-properties table:display="true"/></style:style>'
    + ''.join(f'<style:style style:name="Col{c}" style:family="table-column"><style:table-column-properties style:column-width="{w}cm"/></style:style>' for c, w in WIDTHS.items())
    + ''.join(f'<style:style style:name="{n}" style:family="table-row"><style:table-row-properties style:row-height="{h}cm" style:use-optimal-row-height="false"/></style:style>' for n, h in HEIGHTS.items())
    + '<number:number-style style:name="Number"><number:number number:decimal-places="0" number:min-decimal-places="0" number:min-integer-digits="1" number:grouping="true"/></number:number-style>'
    + '<style:style style:name="Note" style:family="graphic"><style:graphic-properties draw:fill="solid" draw:fill-color="#fff2b3" draw:stroke="solid" svg:stroke-color="#b38600" '
    'svg:stroke-width="0.03cm" draw:textarea-vertical-align="middle" draw:textarea-horizontal-align="center"/><style:paragraph-properties fo:text-align="center"/>'
    '<style:text-properties fo:font-size="10pt"/></style:style>'
    + cell_style('Text') + cell_style('Title', '', 'fo:font-size="16pt" fo:font-weight="bold" fo:color="#8a5a1f"')
    + cell_style('Head', f'{line} fo:background-color="#8a5a1f"', 'fo:font-weight="bold" fo:color="#ffffff"')
    + cell_style('Cell', line) + cell_style('Num', line, data=' style:data-style-name="Number"')
    + cell_style('Sum', f'{line} fo:background-color="#e8edf0"', 'fo:font-weight="bold"', data=' style:data-style-name="Number"'))
styles = (
    FONTS + '<office:styles><style:default-style style:family="table-cell"><style:text-properties style:font-name="Liberation Sans" fo:font-size="10pt" fo:language="en" fo:country="GB"/></style:default-style>'
    '<style:style style:name="Default" style:family="table-cell"/></office:styles><office:automatic-styles><style:page-layout style:name="Page">'
    '<style:page-layout-properties fo:page-width="21cm" fo:page-height="29.7cm" fo:margin="2cm" style:print-orientation="portrait"/>'
    '<style:header-style/><style:footer-style/></style:page-layout></office:automatic-styles>'
    '<office:master-styles><style:master-page style:name="Default" style:page-layout-name="Page"/></office:master-styles>')
save(target('ods'), odf('spreadsheet', 'Heating costs', automatic, body, styles))
