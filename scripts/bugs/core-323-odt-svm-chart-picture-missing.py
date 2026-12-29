#!/usr/bin/env python3
"""Yearly report of a library (ODT) with a bar chart stored as a StarView metafile (SVM)."""
import struct
from office import FONTS, odf, save, target


def p(style, *lines):
    return ''.join(f'<text:p text:style-name="{style}">{t}</text:p>' for t in lines)


def style(name, para='', text='', parent='Standard', attrs=''):
    return (f'<style:style style:name="{name}" style:family="paragraph" style:parent-style-name="{parent}" {attrs}>'
            f'<style:paragraph-properties {para}/><style:text-properties {text}/></style:style>')


def page(name, size='fo:page-width="21cm" fo:page-height="29.7cm" style:print-orientation="portrait"', inner=''):
    return (f'<style:page-layout style:name="{name}"><style:page-layout-properties {size} fo:margin-top="2cm" fo:margin-bottom="2cm" '
            f'fo:margin-left="2.5cm" fo:margin-right="2.5cm"/>{inner}</style:page-layout>')


def master(name, layout, inner=''):
    return f'<style:master-page style:name="{name}" style:page-layout-name="{layout}">{inner}</style:master-page>'


def styles(named, layouts, masters):
    return (FONTS + '<office:styles><style:default-style style:family="paragraph"><style:text-properties style:font-name="Liberation Sans" fo:font-size="11pt" '
            'fo:language="en" fo:country="GB"/></style:default-style><style:style style:name="Standard" style:family="paragraph"/>'
            f'{named}</office:styles><office:automatic-styles>{layouts}</office:automatic-styles><office:master-styles>{masters}</office:master-styles>')


VISITS = [('Q1', 4210), ('Q2', 3875), ('Q3', 2960), ('Q4', 4730)]
WIDTH, HEIGHT = 14000, 6500  # 1/100 mm


def block(data, version=1):
    return struct.pack('<HI', version, len(data)) + data


def action(code, data, version=1):
    return struct.pack('<H', code) + block(data, version)


def colour(rgb):
    """Line and fill colour"""
    return [action(132, struct.pack('<IB', rgb, 1)), action(133, struct.pack('<IB', rgb, 1))]


def rect(left, top, right, bottom):
    return action(103, struct.pack('<4i', left, top, right, bottom))


def font(height, weight):
    name = b'Liberation Sans'
    return action(138, block(struct.pack('<H', len(name)) + name + struct.pack('<Hii9Hh4B', 0, 0, height, 76, 5, 2, weight, 0, 0, 0, 1033, 0, 0, 0, 0, 0, 0)))


def text(x, y, string):
    raw = string.encode()
    return action(112, struct.pack('<iiH', x, y, len(raw)) + raw + struct.pack('<HHH', 0, len(raw), len(raw)) + string.encode('utf-16-le'), 2)


def chart():
    """White background, one bar per quarter with its value above and its name below"""
    records = [*colour(0xffffff), rect(0, 0, WIDTH, HEIGHT), action(136, struct.pack('<H', 0)), action(134, struct.pack('<I', 0x2f3e46)),
               font(500, 5), text(300, 200, 'Visits per quarter, 2025'), font(400, 5)]
    for i, (name, value) in enumerate(VISITS):
        left, top = 1200 + i * 3200, 5500 - value * 3800 // 5000
        records += [*colour(0x3d7ea6), rect(left, top, left + 1900, 5500), text(left + 500, top - 520, f'{value:,}'), text(left + 700, 5750, name)]
    records += [*colour(0x2f3e46), rect(600, 5500, WIDTH - 600, 5530)]
    map_mode = block(struct.pack('<Hii4iB', 0, 0, 0, 1, 1, 1, 1, 1))
    return b'VCLMTF' + block(struct.pack('<I', 0) + map_mode + struct.pack('<iiI', WIDTH, HEIGHT, len(records))) + b''.join(records)


picture = (f'<draw:frame draw:style-name="Chart" draw:name="Visits" text:anchor-type="as-char" svg:width="{WIDTH / 1000}cm" svg:height="{HEIGHT / 1000}cm">'
           '<draw:image xlink:href="Pictures/visits.svm" xlink:type="simple" xlink:show="embed" xlink:actuate="onLoad"/><svg:title>Bar chart: visits per quarter</svg:title></draw:frame>')
body = (
    p('Title', 'The library in 2025') + p('Body', f'The library counted {sum(v for _, v in VISITS):,} visits in 2025. The last quarter was the busiest, because the reading room was open on Sundays from October on.')
    + p('Picture', picture)
    + p('Body', 'The summer was quiet as usual. For four weeks in August only the ground floor was open while the heating was replaced.',
        'We lent 31,640 books, films and games. The most popular book was borrowed 58 times. 412 new readers got a card, most of them children.',
        'Plans for 2026: a second reading group, new shelves for comics and a book return box that can be used day and night.')
    + p('Body', 'Alice Example, Sampletown, January 2026'))
automatic = '<style:style style:name="Chart" style:family="graphic"><style:graphic-properties style:vertical-pos="top" style:vertical-rel="baseline"/></style:style>'
named = (style('Title', 'fo:margin-bottom="0.3cm"', 'fo:font-size="22pt" fo:font-weight="bold" fo:color="#3d7ea6"') + style('Body', 'fo:margin-top="0.3cm" fo:line-height="125%"')
         + style('Picture', 'fo:margin-top="0.5cm" fo:margin-bottom="0.3cm" fo:text-align="center"'))
files = odf('text', 'The library in 2025', automatic, body, styles(named, page('Page'), master('Standard', 'Page')))
files['Pictures/visits.svm'] = chart()
files['META-INF/manifest.xml'] = files['META-INF/manifest.xml'].replace('</manifest:manifest>', '<manifest:file-entry manifest:full-path="Pictures/visits.svm" manifest:media-type="image/x-svm"/></manifest:manifest>')
save(target('odt'), files)
