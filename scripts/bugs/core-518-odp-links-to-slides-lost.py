#!/usr/bin/env python3
"""Parents evening (ODP): a line on the first slide links to the other slides."""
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
    return f'<draw:page draw:name="{name}" draw:style-name="{page_style}" draw:master-page-name="School">{shapes}</draw:page>'


TOPICS = [
    ('Timetable', ['Lessons start at 08:10, doors open at 07:50', 'Swimming on Tuesdays until Easter', 'No lessons on 13 February, staff training']),
    ('Class trip', ['Three days in Exampleville, 18 to 20 May', 'Costs: 95 euros, paid in two parts', 'Forms are due by 27 February']),
    ('Homework', ['About 45 minutes a day', 'The weekly plan is handed out on Mondays', 'Ill for longer? Write to class5b@example.org']),
]


def topic(title, inner):
    return box(2, 1.8, 24, 1.8, p('Title', title)) + box(2, 4.8, 24, 9, inner)


body = (
    slide('Welcome', topic('Parents evening, class 5b', p('Body', 'Thursday, 15 January 2026, 19:00', 'Room 12, first floor', 'Tea and biscuits in the hallway'))
          # Navigation line without any formatting of its own, the links are lost only then
          + box(2, 13.6, 24, 1.2, '<text:p>Go to: ' + ' | '.join(f'<text:a xlink:href="#{t}" xlink:type="simple">{t}</text:a>' for t, _ in TOPICS) + '</text:p>'))
    + ''.join(slide(t, topic(t, p('Body', *lines))) for t, lines in TOPICS)
)

automatic = (
    '<style:style style:name="Page" style:family="drawing-page"/>'
    + style('Plain', 'draw:fill="none" draw:stroke="none" draw:auto-grow-height="false" fo:padding="0cm"')
    + look('Title', 30, '#2a6f77', '', 'fo:font-weight="bold"') + look('Body', 22, '#2f3437', 'fo:margin-bottom="0.6cm"')
)

styles = (
    FONTS + '<office:styles><style:default-style style:family="graphic"><style:text-properties style:font-name="Liberation Sans" fo:font-size="18pt" fo:language="en" fo:country="GB"/></style:default-style></office:styles>'
    '<office:automatic-styles><style:page-layout style:name="Screen"><style:page-layout-properties fo:margin-top="0cm" fo:margin-bottom="0cm" fo:margin-left="0cm" fo:margin-right="0cm" '
    'fo:page-width="28cm" fo:page-height="15.75cm" style:print-orientation="landscape"/></style:page-layout>'
    '<style:style style:name="Paper" style:family="drawing-page"><style:drawing-page-properties draw:fill="solid" draw:fill-color="#ffffff"/></style:style>'
    + style('Bar', 'draw:fill="solid" draw:fill-color="#2a6f77" draw:stroke="none" draw:auto-grow-height="false" draw:textarea-horizontal-align="left"')
    + '</office:automatic-styles><office:master-styles><style:master-page style:name="School" style:page-layout-name="Screen" draw:style-name="Paper">'
    + rect('Bar', at(0, 0, 28, 0.6)) + '</style:master-page></office:master-styles>')

save(target('odp'), odf('presentation', 'Parents evening', automatic, body, styles))
