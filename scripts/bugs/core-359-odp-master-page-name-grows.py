#!/usr/bin/env python3
"""Course slides for beginners in beekeeping (ODP) with the master page "Default"."""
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
    return f'<draw:page draw:name="{name}" draw:style-name="{page_style}" draw:master-page-name="Default">{shapes}</draw:page>'


def topic(title, *lines):
    return slide(title, box(2, 1.8, 24, 1.8, p('Title', title)) + box(2, 4.8, 24, 9, p('Body', *lines)))


body = (
    topic('Beekeeping for beginners', 'Course of the Sampletown Garden Club', 'Six evenings, Thursdays 18:30 to 20:00', 'Room 2, bring something to write')
    + topic('What a colony needs', 'A dry, sunny place out of the wind', 'Water within 200 metres', 'Flowers from March to September', 'At least 15 kg of food for the winter')
)

automatic = (
    '<style:style style:name="Page" style:family="drawing-page"/>'
    + style('Plain', 'draw:fill="none" draw:stroke="none" draw:auto-grow-height="false" fo:padding="0cm"')
    + look('Title', 30, '#8a5a08', '', 'fo:font-weight="bold"') + look('Body', 22, '#2f3437', 'fo:margin-bottom="0.5cm"')
)

styles = (
    FONTS + '<office:styles><style:default-style style:family="graphic"><style:text-properties style:font-name="Liberation Sans" fo:font-size="18pt" fo:language="en" fo:country="GB"/></style:default-style></office:styles>'
    '<office:automatic-styles><style:page-layout style:name="Screen"><style:page-layout-properties fo:margin-top="0cm" fo:margin-bottom="0cm" fo:margin-left="0cm" fo:margin-right="0cm" '
    'fo:page-width="28cm" fo:page-height="15.75cm" style:print-orientation="landscape"/></style:page-layout>'
    '<style:style style:name="Paper" style:family="drawing-page"><style:drawing-page-properties draw:fill="solid" draw:fill-color="#fffaf0"/></style:style>'
    + style('Bar', 'draw:fill="solid" draw:fill-color="#c98a1b" draw:stroke="none" draw:auto-grow-height="false" draw:textarea-horizontal-align="left"')
    + '</office:automatic-styles><office:master-styles><style:master-page style:name="Default" style:page-layout-name="Screen" draw:style-name="Paper">'
    + rect('Bar', at(0, 0, 28, 0.6)) + '</style:master-page></office:master-styles>')

save(target('odp'), odf('presentation', 'Beekeeping for beginners', automatic, body, styles))
