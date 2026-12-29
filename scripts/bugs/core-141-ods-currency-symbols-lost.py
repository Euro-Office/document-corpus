#!/usr/bin/env python3
"""Souvenir price list (ODS): amounts in several currencies, the symbols have no language or country."""
from ods import automatic, cell, cell_style, row, styles, table
from office import odf, save, target

COLOUR, WIDTHS, HEIGHTS = '#1f6f8b', [4.5, 3.4, 3.4, 3.4], {'Row': 0.6}
SOUVENIRS = [('Postcard', 1.2), ('Fridge magnet', 4.5), ('Mug', 9.9), ('Tote bag', 12), ('Poster', 15.5), ('Umbrella', 24.9)]
# Symbol, stands before the number, value of one euro
CURRENCIES = {'Euro': ('€', False, 1), 'Dollar': ('$', True, 1.1), 'Pound': ('£', True, 0.85)}


def price(euros, name):
    symbol, before, rate = CURRENCIES[name]
    value = round(euros * rate, 2)
    shown = f'{symbol}{value:,.2f}' if before else f'{value:,.2f} {symbol}'
    return cell(value, name, shown=shown).replace('value-type="float"', 'value-type="currency"')


number = '<number:number number:decimal-places="2" number:min-decimal-places="2" number:min-integer-digits="1" number:grouping="true"/>'
more = ''
for name, (symbol, before, _) in CURRENCIES.items():
    sign = f'<number:currency-symbol>{symbol}</number:currency-symbol>'
    more += (f'<number:currency-style style:name="N{name}">' + (sign + number if before else number + '<number:text> </number:text>' + sign) + '</number:currency-style>'
             + cell_style(name, 'fo:border="0.5pt solid #b0b7bc"', data=f' style:data-style-name="N{name}"'))
rows = row(cell('Souvenir prices 2026', 'Title')) + row(cell('Visitors can pay in three currencies. Change is given in euros.')) + row()
rows += row(*(cell(t, 'Head') for t in ('Item', 'Euro', 'US dollar', 'Pound')))
rows += ''.join(row(cell(item, 'Cell'), *(price(euros, name) for name in CURRENCIES)) for item, euros in SOUVENIRS)
rows += row() + row(cell('Visitor centre Sampletown, 1 Example Road'))
save(target('ods'), odf('spreadsheet', 'Souvenir prices', automatic(WIDTHS, HEIGHTS, COLOUR, more), table('Prices', WIDTHS, rows), styles()))
