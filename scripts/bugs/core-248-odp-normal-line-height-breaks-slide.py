#!/usr/bin/env python3
"""Canteen menu (ODP) whose text uses the line height "normal"."""
from office import FONTS, odf, save, target


def style(name, graphic='', para='', text=''):
    parts = (('graphic', graphic), ('paragraph', para), ('text', text))
    return f'<style:style style:name="{name}" style:family="graphic">' + ''.join(f'<style:{k}-properties {v}/>' for k, v in parts if v) + '</style:style>'


def p(look, *lines):
    """look: name of a paragraph style"""
    return ''.join(f'<text:p text:style-name="{look}">{t}</text:p>' for t in lines)


def look(name, size, color, para='', text=''):
    return (f'<style:style style:name="{name}" style:family="paragraph"><style:paragraph-properties {para}/>'
            f'<style:text-properties style:font-name="Liberation Sans" fo:font-family="\'Liberation Sans\'" fo:font-size="{size}pt" fo:color="{color}" {text}/></style:style>')


def at(x, y, w, h):
    return f'svg:x="{x}cm" svg:y="{y}cm" svg:width="{w}cm" svg:height="{h}cm"'


def box(x, y, w, h, text):
    return f'<draw:frame draw:style-name="Plain" {at(x, y, w, h)}><draw:text-box>{text}</draw:text-box></draw:frame>'


def rect(name, place, text=''):
    return (f'<draw:custom-shape draw:style-name="{name}" {place}>{text}<draw:enhanced-geometry svg:viewBox="0 0 21600 21600" draw:type="rectangle" '
            'draw:enhanced-path="M 0 0 L 21600 0 21600 21600 0 21600 0 0 Z N"/></draw:custom-shape>')


def slide(name, shapes, page_style='Page'):
    return f'<draw:page draw:name="{name}" draw:style-name="{page_style}" draw:master-page-name="Canteen">{shapes}</draw:page>'


MENU = [
    ('Monday', 'Lentil soup with bread', '4.20'), ('Tuesday', 'Pasta with tomato sauce', '4.60'), ('Wednesday', 'Vegetable curry with rice', '5.10'),
    ('Thursday', 'Potato pancakes, apple sauce', '4.40'), ('Friday', 'Baked fish with potatoes', '5.80'),
]
body = (
    slide('Menu', box(2, 1.6, 24, 1.8, p('Title', 'Canteen menu, 12 to 16 January')) + box(2, 4.4, 5, 9, p('Day', *(d for d, _, _ in MENU)))
          + box(7.5, 4.4, 14, 9, p('Body', *(m for _, m, _ in MENU))) + box(22, 4.4, 4, 9, p('Price', *(c for _, _, c in MENU))))
    + slide('Good to know', box(2, 1.6, 24, 1.8, p('Title', 'Good to know')) + box(2, 4.4, 24, 9, p(
        'Body', 'Open from 11:45 to 13:45', 'All prices in euros, guests pay 1.50 more', 'Ask at the counter for the list of allergens', 'Bring your own box, we fill it for you')))
)

automatic = (
    '<style:style style:name="Page" style:family="drawing-page"/>'
    + style('Plain', 'draw:fill="none" draw:stroke="none" draw:auto-grow-height="false" fo:padding="0cm"')
    + look('Title', 28, '#355a27', 'fo:line-height="normal"', 'fo:font-weight="bold"') + look('Day', 20, '#355a27', 'fo:line-height="normal" fo:margin-bottom="0.6cm"', 'fo:font-weight="bold"')
    + look('Body', 20, '#2f3437', 'fo:line-height="normal" fo:margin-bottom="0.6cm"') + look('Price', 20, '#2f3437', 'fo:line-height="normal" fo:margin-bottom="0.6cm" fo:text-align="end"')
)

styles = (
    FONTS + '<office:styles><style:default-style style:family="graphic"><style:text-properties style:font-name="Liberation Sans" fo:font-size="18pt" fo:language="en" fo:country="GB"/></style:default-style></office:styles>'
    '<office:automatic-styles><style:page-layout style:name="Screen"><style:page-layout-properties fo:margin-top="0cm" fo:margin-bottom="0cm" fo:margin-left="0cm" fo:margin-right="0cm" '
    'fo:page-width="28cm" fo:page-height="15.75cm" style:print-orientation="landscape"/></style:page-layout>'
    '<style:style style:name="Paper" style:family="drawing-page"><style:drawing-page-properties draw:fill="solid" draw:fill-color="#ffffff"/></style:style>'
    + style('Bar', 'draw:fill="solid" draw:fill-color="#4d7c3a" draw:stroke="none" draw:auto-grow-height="false" draw:textarea-horizontal-align="left"')
    + '</office:automatic-styles><office:master-styles><style:master-page style:name="Canteen" style:page-layout-name="Screen" draw:style-name="Paper">'
    + rect('Bar', at(0, 0, 28, 0.6)) + '</style:master-page></office:master-styles>')

save(target('odp'), odf('presentation', 'Canteen menu', automatic, body, styles))
