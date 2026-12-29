#!/usr/bin/env python3
"""Safety briefing (ODP) with speaker notes on every slide. The master page has no notes page of its own."""
from office import FONTS, odf, save, target


def style(name, graphic):
    return f'<style:style style:name="{name}" style:family="graphic"><style:graphic-properties {graphic}/></style:style>'


def look(name, size, color, bold=''):
    return (f'<style:style style:name="{name}" style:family="paragraph"><style:paragraph-properties fo:margin-bottom="0.5cm"/>'
            f'<style:text-properties style:font-name="Liberation Sans" fo:font-size="{size}pt" fo:color="{color}"{bold}/></style:style>')


def box(x, y, w, h, look, *lines):
    text = ''.join(f'<text:p text:style-name="{look}">{t}</text:p>' for t in lines)
    return f'<draw:frame draw:style-name="Plain" svg:x="{x}cm" svg:y="{y}cm" svg:width="{w}cm" svg:height="{h}cm"><draw:text-box>{text}</draw:text-box></draw:frame>'


SLIDES = [
    ('Climbing hall: safety briefing', ['For everyone who climbs here for the first time', 'Takes ten minutes, no equipment needed', 'Sampletown climbing hall, spring 2026'],
     ['Welcome the group and check the list of names.', 'Ask who has climbed before.']),
    ('Before you climb', ['Check knot and harness of your partner', 'Empty your pockets, take off rings', 'Tie long hair back'],
     ['Show the figure-eight knot twice, slowly.', 'Let every pair check each other.']),
    ('On the wall', ['Only one climber per rope', 'Keep the area under the wall clear', 'Call "off belay" and wait for the answer'],
     ['Point out the marked area on the floor.', 'Hand out the hall rules at the end.']),
]
body = ''.join(
    f'<draw:page draw:name="Slide {i}" draw:style-name="Page" draw:master-page-name="Hall">' + box(2, 1.8, 24, 1.8, 'Title', title) + box(2, 4.8, 24, 9, 'Body', *lines)
    + f'<presentation:notes draw:style-name="Page"><draw:page-thumbnail svg:x="3cm" svg:y="2cm" svg:width="15cm" svg:height="8.4cm" draw:page-number="{i}"/>'
    + box(2, 12, 17, 12, 'Note', *notes) + '</presentation:notes></draw:page>' for i, (title, lines, notes) in enumerate(SLIDES, 1))

automatic = (
    '<style:style style:name="Page" style:family="drawing-page"/>'
    + style('Plain', 'draw:fill="none" draw:stroke="none" draw:auto-grow-height="false" fo:padding="0cm"')
    + look('Title', 30, '#8a3b12', ' fo:font-weight="bold"') + look('Body', 22, '#2f3437') + look('Note', 14, '#2f3437'))
bar = ('<draw:custom-shape draw:style-name="Bar" svg:x="0cm" svg:y="0cm" svg:width="28cm" svg:height="0.6cm"><draw:enhanced-geometry svg:viewBox="0 0 21600 21600" '
       'draw:type="rectangle" draw:enhanced-path="M 0 0 L 21600 0 21600 21600 0 21600 0 0 Z N"/></draw:custom-shape>')
# The master page has no presentation:notes element. Writers may leave it out
styles = (
    FONTS + '<office:styles><style:default-style style:family="graphic"><style:text-properties style:font-name="Liberation Sans" fo:font-size="18pt" fo:language="en" fo:country="GB"/></style:default-style></office:styles>'
    '<office:automatic-styles><style:page-layout style:name="Screen"><style:page-layout-properties fo:margin-top="0cm" fo:margin-bottom="0cm" fo:margin-left="0cm" fo:margin-right="0cm" '
    'fo:page-width="28cm" fo:page-height="15.75cm" style:print-orientation="landscape"/></style:page-layout>'
    '<style:style style:name="Paper" style:family="drawing-page"><style:drawing-page-properties draw:fill="solid" draw:fill-color="#ffffff"/></style:style>'
    + style('Bar', 'draw:fill="solid" draw:fill-color="#c8591d" draw:stroke="none"') + '</office:automatic-styles><office:master-styles>'
    f'<style:master-page style:name="Hall" style:page-layout-name="Screen" draw:style-name="Paper">{bar}</style:master-page></office:master-styles>')
save(target('odp'), odf('presentation', 'Safety briefing', automatic, body, styles))
