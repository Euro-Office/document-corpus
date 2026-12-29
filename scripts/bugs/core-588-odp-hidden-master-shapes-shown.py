#!/usr/bin/env python3
"""Photo evening of a club (ODP): the first slide hides the bar and the badge of the master page."""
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
    return f'<draw:page draw:name="{name}" draw:style-name="{page_style}" draw:master-page-name="Photo club">{shapes}</draw:page>'


body = (
    slide('Welcome', box(3, 4.6, 22, 3, p('Cover', 'Photo evening')) + box(3, 7.8, 22, 1.5, p('CoverSmall', 'Sampletown Photo Club, 15 January 2026')), 'Night')
    + slide('Programme', box(2, 2, 20, 1.8, p('Title', 'Programme')) + box(2, 4.8, 23, 8, p(
        'Body', '19:00 Doors open, prints are hung up', '19:30 Slide show: a year at the lake', '20:15 Break with tea and cake', '20:45 Vote for the picture of the year')))
    + slide('Next dates', box(2, 2, 20, 1.8, p('Title', 'Next dates')) + box(2, 4.8, 23, 8, p(
        'Body', '7 February Winter walk, meet at the old bridge', '12 March Workshop: portraits with one lamp', '9 April Members bring five pictures each')))
)

automatic = (
    '<style:style style:name="Page" style:family="drawing-page"/>'
    + style('Plain', 'draw:fill="none" draw:stroke="none" draw:auto-grow-height="false" fo:padding="0cm"')
    # The first slide has its own dark background and hides the shapes of the master page
    + '<style:style style:name="Night" style:family="drawing-page"><style:drawing-page-properties draw:fill="solid" draw:fill-color="#1d2433" '
    'presentation:background-visible="true" presentation:background-objects-visible="false"/></style:style>'
    + look('Cover', 44, '#ffffff', 'fo:text-align="center"', 'fo:font-weight="bold"') + look('CoverSmall', 20, '#d8dce6', 'fo:text-align="center"')
    + look('Title', 30, '#8c2f39', '', 'fo:font-weight="bold"') + look('Body', 20, '#2f3437', 'fo:margin-bottom="0.5cm"')
)

styles = (
    FONTS + '<office:styles><style:default-style style:family="graphic"><style:text-properties style:font-name="Liberation Sans" fo:font-size="18pt" fo:language="en" fo:country="GB"/></style:default-style></office:styles>'
    '<office:automatic-styles><style:page-layout style:name="Screen"><style:page-layout-properties fo:margin-top="0cm" fo:margin-bottom="0cm" fo:margin-left="0cm" fo:margin-right="0cm" '
    'fo:page-width="28cm" fo:page-height="15.75cm" style:print-orientation="landscape"/></style:page-layout>'
    '<style:style style:name="Paper" style:family="drawing-page"><style:drawing-page-properties draw:fill="solid" draw:fill-color="#fffdf8"/></style:style>'
    + style('Bar', 'draw:fill="solid" draw:fill-color="#8c2f39" draw:stroke="none" draw:auto-grow-height="false" draw:textarea-horizontal-align="left"')
    + look('Badge', 14, '#ffffff', '', 'fo:font-weight="bold"')
    + '</office:automatic-styles><office:master-styles><style:master-page style:name="Photo club" style:page-layout-name="Screen" draw:style-name="Paper">'
    + rect('Bar', at(0, 0, 28, 1.1)) + rect('Bar', at(22.6, 13.6, 4.4, 1.3), '<text:p text:style-name="Badge">Photo Club</text:p>')
     + '</style:master-page></office:master-styles>')

save(target('odp'), odf('presentation', 'Photo evening', automatic, body, styles))
