#!/usr/bin/env python3
"""Flooring samples (ODP): four rectangles filled with a stretched picture, three with a picture size of 0, one with 2 cm."""
from office import FONTS, odf, png, save, target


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
    return f'<draw:page draw:name="{name}" draw:style-name="{page_style}" draw:master-page-name="Showroom">{shapes}</draw:page>'


def planks(light, dark, wide):
    def pixel(x, y):
        board = y // wide
        if y % wide == 0 or (x + board * 37) % 96 == 0:
            return dark
        grain = (x // 7 + y * 5 + board * 11) % 9 * 2
        return tuple(v - grain - board % 3 * 8 for v in light)
    return png(160, 120, pixel)


SAMPLES = [
    ('Oak', 'Oak, oiled', '42 euros per square metre', planks((205, 164, 112), (120, 84, 48), 20), '0cm'),
    ('Walnut', 'Walnut, matt', '58 euros per square metre', planks((128, 88, 62), (66, 42, 28), 20), '0cm'),
    ('Slate', 'Slate tiles', '49 euros per square metre', planks((112, 120, 128), (208, 210, 212), 40), '0cm'),
    ('Terracotta', 'Terracotta tiles', '37 euros per square metre', planks((202, 112, 78), (236, 222, 206), 40), '2cm'),
]
body = slide('Samples', box(2, 1.5, 24, 1.8, p('Title', 'Flooring samples')) + ''.join(
    rect(name, at(2 + i * 6.2, 4.4, 5.4, 5.4)) + box(2 + i * 6.2, 10.2, 5.8, 2.6, p('Label', label) + p('Small', price))
    for i, (name, label, price, _, _) in enumerate(SAMPLES)) + box(2, 13.6, 24, 1, p('Small', 'Prices without laying. All samples can be borrowed for a week.')))

automatic = (
    '<style:style style:name="Page" style:family="drawing-page"/>'
    + style('Plain', 'draw:fill="none" draw:stroke="none" draw:auto-grow-height="false" fo:padding="0cm"')
    + ''.join(style(name, f'draw:fill="bitmap" draw:fill-image-name="{name}" style:repeat="stretch" draw:fill-image-width="{size}" draw:fill-image-height="{size}" '
                    'draw:stroke="solid" svg:stroke-width="0.03cm" svg:stroke-color="#5b4636"') for name, _, _, _, size in SAMPLES)
    + look('Title', 30, '#5b4636', '', 'fo:font-weight="bold"') + look('Label', 16, '#2f3437', '', 'fo:font-weight="bold"') + look('Small', 12, '#5f666b')
)

styles = (
    FONTS + '<office:styles>' + ''.join(
        f'<draw:fill-image draw:name="{name}" xlink:href="Pictures/{name.lower()}.png" xlink:type="simple" xlink:show="embed" xlink:actuate="onLoad"/>' for name, *_ in SAMPLES)
    + '<style:default-style style:family="graphic"><style:text-properties style:font-name="Liberation Sans" fo:font-size="18pt" fo:language="en" fo:country="GB"/></style:default-style></office:styles>'
    '<office:automatic-styles><style:page-layout style:name="Screen"><style:page-layout-properties fo:margin-top="0cm" fo:margin-bottom="0cm" fo:margin-left="0cm" fo:margin-right="0cm" '
    'fo:page-width="28cm" fo:page-height="15.75cm" style:print-orientation="landscape"/></style:page-layout>'
    '<style:style style:name="Paper" style:family="drawing-page"><style:drawing-page-properties draw:fill="solid" draw:fill-color="#ffffff"/></style:style>'
    + style('Bar', 'draw:fill="solid" draw:fill-color="#5b4636" draw:stroke="none" draw:auto-grow-height="false" draw:textarea-horizontal-align="left"')
    + '</office:automatic-styles><office:master-styles><style:master-page style:name="Showroom" style:page-layout-name="Screen" draw:style-name="Paper">'
    + rect('Bar', at(0, 0, 28, 0.6)) + '</style:master-page></office:master-styles>')

save(target('odp'), odf('presentation', 'Flooring samples', automatic, body, styles,
                             {f'Pictures/{name.lower()}.png': ('image/png', data) for name, _, _, data, _ in SAMPLES}))
