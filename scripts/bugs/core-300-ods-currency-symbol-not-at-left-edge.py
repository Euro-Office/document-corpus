#!/usr/bin/env python3
"""Cash book (ODS) with an accounting format: the euro sign stands at the left edge of the cell, the amount at the right."""
from ods import automatic, cell, cell_style, row, styles, table
from office import odf, save, target

COLOUR, WIDTHS, HEIGHTS = '#8a5a00', [2.5, 6.5, 3.2, 3.2], {'Row': 0.6}
ENTRIES = [('5 Jan', 'Balance from December', 412.6, 0), ('8 Jan', 'Cake sale', 186.5, 0), ('9 Jan', 'Paper and pens', 0, 34.95), ('14 Jan', 'Membership fees', 1250, 0), ('15 Jan', 'Room rent', 0, 180), ('21 Jan', 'Stamps', 0, 9.6),
           ('27 Jan', 'Donation box', 57.35, 0), ('30 Jan', 'New coffee machine', 0, 129)]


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
body = table('January', WIDTHS, rows, ' xmlns:of="urn:oasis:names:tc:opendocument:xmlns:of:1.2"')
save(target('ods'), odf('spreadsheet', 'Cash book', automatic(WIDTHS, HEIGHTS, COLOUR, accounting), body, styles()))
