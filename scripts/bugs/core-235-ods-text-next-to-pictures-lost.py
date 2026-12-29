#!/usr/bin/env python3
"""Campsite overview (ODS): the cell of each pitch holds its name and one to three small pictures for what it offers."""
from ods import automatic, cell, row, styles, table
from office import odf, png, save, target

COLOUR, WIDTHS, HEIGHTS = '#606c38', [7.5, 3, 5], {'Row': 0.6, 'Tall': 1.4}
PITCHES = [('Meadow', 'PW', 'from 18 euros', 'Quiet, next to the stream'), ('Forest edge', 'P', 'from 16 euros', 'Shade in the afternoon'), ('Terrace', 'PWT', 'from 24 euros', 'View over the valley'),
           ('Lakeside', 'PW', 'from 27 euros', 'Book early in summer'), ('Tent field', 'W', 'from 9 euros', 'No cars')]
ICONS = {'P': ('Power', (230, 160, 0)), 'W': ('Water', (40, 120, 200)), 'T': ('Toilets', (120, 70, 150))}


def icon(kind, position):
    """Small picture at the right side of the cell"""
    return (f'<draw:frame draw:name="{ICONS[kind][0]}" draw:z-index="{position}" svg:width="0.8cm" svg:height="0.8cm" svg:x="{4.3 + position}cm" svg:y="0.3cm">'
            f'<draw:image xlink:href="Pictures/{kind}.png" xlink:type="simple" xlink:show="embed" xlink:actuate="onLoad"/></draw:frame>')


rows = row(cell('Pitches at the Sampletown campsite', 'Title')) + row(cell('Yellow: power, blue: water, purple: toilets close by. Prices per night for two people.')) + row()
rows += row(*(cell(t, 'Head') for t in ('Pitch', 'Price', 'Remarks')))
rows += ''.join(row(cell(name, 'Cell', more=''.join(icon(k, n) for n, k in enumerate(offers))), cell(price, 'Cell'), cell(text, 'Cell'), style='Tall') for name, offers, price, text in PITCHES)
disc = lambda colour: png(48, 48, lambda x, y: colour if (x - 23.5) ** 2 + (y - 23.5) ** 2 < 500 else (255, 255, 255))
pictures = {f'Pictures/{k}.png': ('image/png', disc(colour)) for k, (_, colour) in ICONS.items()}
save(target('ods'), odf('spreadsheet', 'Pitches at the campsite', automatic(WIDTHS, HEIGHTS, COLOUR), table('Pitches', WIDTHS, rows), styles(), pictures))
