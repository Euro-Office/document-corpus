#!/usr/bin/env python3
"""Cash book (ODS) with an accounting format: the euro sign stands at the left edge of the cell, the amount at the right."""
from office import FONTS, escape, odf, save, target

PORTRAIT = 'fo:page-width="21cm" fo:page-height="29.7cm" fo:margin="2cm" style:print-orientation="portrait"'
COLOUR, WIDTHS, HEIGHTS = '#8a5a00', [2.5, 6.5, 3.2, 3.2], {'Row': 0.6}
ENTRIES = [('5 Jan', 'Balance from December', 412.6, 0), ('8 Jan', 'Cake sale', 186.5, 0), ('9 Jan', 'Paper and pens', 0, 34.95), ('14 Jan', 'Membership fees', 1250, 0), ('15 Jan', 'Room rent', 0, 180), ('21 Jan', 'Stamps', 0, 9.6),
           ('27 Jan', 'Donation box', 57.35, 0), ('30 Jan', 'New coffee machine', 0, 129)]
QUOTE = {'"': '&quot;'}


def cell(value=None, style='Text', formula='', shown=None, attrs='', more=''):
    """One cell. shown: the displayed text when it is not simply the value, more: markup after the text, such as a picture"""
    attrs += f' table:formula="{escape(formula, QUOTE)}"' if formula else ''
    if value is None:
        return f'<table:table-cell table:style-name="{style}"{attrs}>{more}</table:table-cell>'
    if isinstance(value, str):
        kind = 'office:value-type="string"'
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
        + cell_style('Text') + cell_style('Title', '', f'fo:font-size="16pt" fo:font-weight="bold" fo:color="{COLOUR}"')
        + cell_style('Head', f'{line} fo:background-color="{COLOUR}"', 'fo:font-weight="bold" fo:color="#ffffff"')
        + cell_style('Cell', f'{line} fo:wrap-option="wrap"') + cell_style('Num', line, data=' style:data-style-name="Number"')
        + cell_style('Sum', f'{line} fo:background-color="#e8edf0"', 'fo:font-weight="bold"', data=' style:data-style-name="Number"') + more)


def styles(page=PORTRAIT, header='<style:header-style/>', footer='<style:footer-style/>', master='', size='fo:font-size="10pt"'):
    """Default cell style, one page style. header and footer: their layout, master: their content"""
    return (
        FONTS + f'<office:styles><style:default-style style:family="table-cell"><style:text-properties style:font-name="Liberation Sans" {size} fo:language="en" fo:country="GB"/></style:default-style>'
        '<style:style style:name="Default" style:family="table-cell"/></office:styles>'
        f'<office:automatic-styles><style:page-layout style:name="Page"><style:page-layout-properties {page}/>{header}{footer}</style:page-layout></office:automatic-styles>'
        f'<office:master-styles><style:master-page style:name="Default" style:page-layout-name="Page">{master}</style:master-page></office:master-styles>')


def money(value, style='Money', formula=''):
    return cell(value, style, formula, f'€ {value:,.2f}') if value else cell(None, style)


rows = row(cell('Cash book, January 2026', 'Title')) + row(cell('Parents\' association of the Sampletown school')) + row() + row(*(cell(t, 'Head') for t in ('Date', 'What', 'In', 'Out')))
rows += ''.join(row(cell(day, 'Cell'), cell(what, 'Cell'), money(i), money(o)) for day, what, i, o in ENTRIES)
total_in, total_out = (round(sum(e[n] for e in ENTRIES), 2) for n in (2, 3))
last = len(ENTRIES) + 4
rows += row(cell('Total', 'Sum'), cell(None, 'Sum'), money(total_in, 'Total', f'of:=SUM([.C5:.C{last}])'), money(total_out, 'Total', f'of:=SUM([.D5:.D{last}])'))
rows += row(cell('In the box', 'Sum'), cell(None, 'Sum'), money(round(total_in - total_out, 2), 'Total', f'of:=[.C{last + 1}]-[.D{last + 1}]'), cell(None, 'Sum'))
box, data = 'fo:border="0.5pt solid #b0b7bc"', ' style:data-style-name="Euro"'
accounting = (
    # The fill character is a space: it is repeated until the cell is full
    '<number:number-style style:name="Euro"><number:text>€</number:text><number:fill-character> </number:fill-character>'
    '<number:number number:decimal-places="2" number:min-decimal-places="2" number:min-integer-digits="1" number:grouping="true"/></number:number-style>'
    + cell_style('Money', box, data=data) + cell_style('Total', f'{box} fo:background-color="#e8edf0"', 'fo:font-weight="bold"', data=data))
body = table('January', rows, ' xmlns:of="urn:oasis:names:tc:opendocument:xmlns:of:1.2"')
save(target('ods'), odf('spreadsheet', 'Cash book', automatic(accounting), body, styles()))
