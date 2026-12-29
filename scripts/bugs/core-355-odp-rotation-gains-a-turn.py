#!/usr/bin/env python3
"""Poster of a flea market (ODP) with a tilted stamp and tilted price tags."""
import math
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
    return f'<draw:page draw:name="{name}" draw:style-name="{page_style}" draw:master-page-name="Poster">{shapes}</draw:page>'


def tilted(name, degrees, x, y, w, h, text):
    # ODF turns counterclockwise and in radians
    return rect(name, f'svg:width="{w}cm" svg:height="{h}cm" draw:transform="rotate ({math.radians(-degrees):.10f}) translate ({x}cm {y}cm)"', text)


body = slide('Poster', box(2, 1.8, 17, 2.6, p('Title', 'Flea market')) + box(2, 4.8, 15, 8.5, p(
    'Body', 'Saturday, 23 May 2026, 10:00 to 16:00', 'Schoolyard, Example Road 12, Sampletown', 'Books, toys, tools and plants', 'Tables: register by 9 May, market@example.org'))
    + tilted('Stamp', -12, 18.6, 3.4, 7, 2.4, p('Loud', 'Free entry'))
    + tilted('Tag', 8, 18.8, 7.4, 6.4, 1.8, p('Quiet', 'Table: 8 euros'))
    + tilted('Tag', -6, 18.4, 11.6, 6.4, 1.8, p('Quiet', 'Coffee: 1 euro')))

automatic = (
    '<style:style style:name="Page" style:family="drawing-page"/>'
    + style('Plain', 'draw:fill="none" draw:stroke="none" draw:auto-grow-height="false" fo:padding="0cm"')
    + style('Stamp', 'draw:fill="solid" draw:fill-color="#b03a2e" draw:stroke="none" draw:auto-grow-height="false" draw:textarea-vertical-align="middle"')
    + style('Tag', 'draw:fill="solid" draw:fill-color="#f4d58d" draw:stroke="solid" svg:stroke-width="0.05cm" svg:stroke-color="#8a5a08" draw:auto-grow-height="false" draw:textarea-vertical-align="middle"')
    + look('Title', 48, '#b03a2e', '', 'fo:font-weight="bold"') + look('Body', 20, '#2f3437', 'fo:margin-bottom="0.5cm"')
    + look('Loud', 24, '#ffffff', 'fo:text-align="center"', 'fo:font-weight="bold"') + look('Quiet', 18, '#5a3c06', 'fo:text-align="center"')
)

styles = (
    FONTS + '<office:styles><style:default-style style:family="graphic"><style:text-properties style:font-name="Liberation Sans" fo:font-size="18pt" fo:language="en" fo:country="GB"/></style:default-style></office:styles>'
    '<office:automatic-styles><style:page-layout style:name="Screen"><style:page-layout-properties fo:margin-top="0cm" fo:margin-bottom="0cm" fo:margin-left="0cm" fo:margin-right="0cm" '
    'fo:page-width="28cm" fo:page-height="15.75cm" style:print-orientation="landscape"/></style:page-layout>'
    '<style:style style:name="Paper" style:family="drawing-page"><style:drawing-page-properties draw:fill="solid" draw:fill-color="#fdf6e3"/></style:style>'
    + style('Bar', 'draw:fill="solid" draw:fill-color="#b03a2e" draw:stroke="none" draw:auto-grow-height="false" draw:textarea-horizontal-align="left"')
    + '</office:automatic-styles><office:master-styles><style:master-page style:name="Poster" style:page-layout-name="Screen" draw:style-name="Paper">'
    + rect('Bar', at(0, 0, 28, 0.6)) + '</style:master-page></office:master-styles>')

save(target('odp'), odf('presentation', 'Flea market', automatic, body, styles))
