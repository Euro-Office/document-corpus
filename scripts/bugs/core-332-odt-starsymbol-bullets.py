#!/usr/bin/env python3
"""Packing list for a school trip (ODT) with bullets in StarSymbol, as old office versions wrote them."""
from odt import master, p, page, style, styles
from office import odf, save, target

LISTS = [('Clothes', 'Arrow', ['Rain jacket and rubber boots', 'Warm jumper', 'Four sets of underwear and socks', 'Swimming things and a towel']),
         ('Bed and bathroom', 'Tick', ['Sleeping bag', 'Pillowcase', 'Toothbrush and toothpaste', 'Medicine, with a note from your parents']),
         ('Rucksack', 'Dot', ['Drinking bottle', 'Lunch for the first day', 'Pencil and notebook', 'Pocket money, not more than 20 euros'])]
body = p('Title', 'Packing list for the class trip') + p('Body', 'We leave on Monday 11 May 2026 at 8:15 from the school gate and are back on Thursday at 15:00.')
for head, bullet, items in LISTS:
    body += p('Head', head) + f'<text:list text:style-name="{bullet}">' + ''.join(f'<text:list-item>{p("Item", t)}</text:list-item>' for t in items) + '</text:list>'
body += p('Body', 'Please leave phones and game consoles at home. Questions: class4@example.org')


def bullets(name, char):
    return (f'<text:list-style style:name="{name}"><text:list-level-style-bullet text:level="1" text:bullet-char="{char}">'
            '<style:list-level-properties text:space-before="0.5cm" text:min-label-width="0.8cm"/><style:text-properties style:font-name="StarSymbol"/></text:list-level-style-bullet></text:list-style>')


automatic = bullets('Arrow', '\u2794') + bullets('Tick', '\u2714') + bullets('Dot', '\u25cf')
named = (style('Title', 'fo:margin-bottom="0.3cm"', 'fo:font-size="22pt" fo:font-weight="bold" fo:color="#23527c"') + style('Head', 'fo:margin-top="0.6cm" fo:margin-bottom="0.1cm"', 'fo:font-size="13pt" fo:font-weight="bold" fo:color="#23527c"')
         + style('Body', 'fo:margin-top="0.4cm" fo:line-height="120%"') + style('Item', 'fo:line-height="140%"'))
face = '<style:font-face style:name="StarSymbol" svg:font-family="StarSymbol" style:font-charset="x-symbol"/></office:font-face-decls>'
files = odf('text', 'Packing list for the class trip', automatic, body, styles(named, page('Page'), master('Standard', 'Page')))
files['content.xml'] = files['content.xml'].replace('</office:font-face-decls>', face)
save(target('odt'), files)
