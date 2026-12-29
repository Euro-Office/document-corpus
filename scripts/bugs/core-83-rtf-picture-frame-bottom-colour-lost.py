#!/usr/bin/env python3
"""Colour guide for a paint workshop (RTF): the picture of the sample card has a red frame."""
from office import png, target

W, H = 240, 160


def card(x, y):
    """Six paint samples"""
    if x % 80 < 8 or y % 80 < 8 or x % 80 >= 72 or y % 80 >= 72:
        return 250, 248, 242
    return ((214, 178, 92), (142, 168, 128), (120, 150, 178), (196, 124, 98), (176, 160, 190), (110, 104, 98))[x // 80 + 3 * (y // 80)]


def sp(name, value):
    return r'{\sp{\sn %s}{\sv %s}}' % (name, value)


RED = 0xC0 | 0x39 << 8 | 0x2B << 16
data = png(W, H, card).hex()
# A picture in the line of text with one line colour for the whole frame
pict = (r'{\pict{\*\picprop' + sp('shapeType', 75) + sp('fLine', 1) + sp('lineColor', RED) + sp('lineWidth', 38100) + '}'
        + r'\picw%d\pich%d\picwgoal%d\pichgoal%d\pngblip ' % (W * 26, H * 26, W * 20, H * 20) + '\n' + '\n'.join(data[i:i + 128] for i in range(0, len(data), 128)) + '}')

PAINTS = [('Sand', '12.50'), ('Sage', '13.80'), ('Harbour', '13.80'), ('Clay', '12.50'), ('Lavender', '14.20'), ('Slate', '14.20')]
head = r'\pard\sb280\sa100\keepn\cf2\b\fs26 %s\b0\cf1\fs22\par'
body = [
    r'\pard\sa60\cf2\b\fs36 Paint workshop: the sample card\b0\cf1\fs22\par',
    r'\pard\sa160 Sampletown craft evenings, January 2026\par',
    r'\pard\sa300 The card shows the six wall paints of the workshop. The red frame is part of the card, hold it against the wall in daylight.\par',
    r'\pard\sa300\qc ' + pict + r'\par',
    head % 'Paints, price per litre in euros',
    *(r'\pard\tx3000\sa80 %s\tab %s\par' % paint for paint in PAINTS),
    head % 'Order',
    r'\pard\sa120 Choose one or two paints and tell us at paint@example.org by 23 January.\par',
]
rtf = '\n'.join([
    r'{\rtf1\ansi\ansicpg1252\deff0\deflang2057{\fonttbl{\f0\fswiss\fcharset0 Liberation Sans;}}',
    r'{\colortbl;\red0\green0\blue0;\red90\green62\blue43;}',
    r'{\info{\title Paint workshop}{\author Alice Example}{\creatim\yr2026\mo1\dy15\hr9\min0}}',
    r'\paperw11906\paperh16838\margl1304\margr1304\margt1134\margb1134\f0\fs22', *body, '}', ''])
target('rtf').write_bytes(rtf.encode('ascii'))
print(target('rtf'))
