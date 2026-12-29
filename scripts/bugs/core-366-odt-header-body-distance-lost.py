#!/usr/bin/env python3
"""Minutes of a parents' meeting (ODT) with a set distance between header, text and footer."""
from office import FONTS, odf, save, target


def p(style, *lines):
    return ''.join(f'<text:p text:style-name="{style}">{t}</text:p>' for t in lines)


def table(name, widths, rows):
    """First row is the head. Returns the automatic styles and the table"""
    auto = f'<style:style style:name="{name}" style:family="table"><style:table-properties style:width="{sum(widths)}cm" fo:margin-top="0.3cm" fo:margin-bottom="0.3cm" table:align="left"/></style:style>'
    auto += ''.join(f'<style:style style:name="{name}.{i}" style:family="table-column"><style:table-column-properties style:column-width="{w}cm"/></style:style>' for i, w in enumerate(widths))
    auto += (f'<style:style style:name="{name}.Cell" style:family="table-cell"><style:table-cell-properties fo:padding="0.12cm" fo:border="0.5pt solid #7f8c8d"/></style:style>'
             f'<style:style style:name="{name}.Head" style:family="table-cell"><style:table-cell-properties fo:padding="0.12cm" fo:border="0.5pt solid #7f8c8d" fo:background-color="#dfe8ec"/></style:style>')
    auto += style(f'{name}.Label', '', 'fo:font-weight="bold"', 'Cell')
    xml = f'<table:table table:name="{name}" table:style-name="{name}">' + ''.join(f'<table:table-column table:style-name="{name}.{i}"/>' for i in range(len(widths)))
    for n, row in enumerate(rows):
        xml += '<table:table-row>' + ''.join(f'<table:table-cell table:style-name="{name}.{"Cell" if n else "Head"}" office:value-type="string">'
                                             f'{p("Cell" if n else f"{name}.Label", c)}</table:table-cell>' for c in row) + '</table:table-row>'
    return auto, xml + '</table:table>'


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


automatic, tasks = table('Tasks', [8.5, 4, 3.5], [
    ('Task', 'Who', 'Until'), ('Ask three companies for a quote for the awning', 'Alice Example', '6 February'), ('Collect the list of cake donations', 'Bob Example', '13 March'),
    ('Book the hall for the summer party', 'Carol Example', '30 January')])
body = p('Title', 'Minutes of the parents’ meeting') + p('Body', 'Date: 14 January 2026, 19:00 to 20:40. Place: Room 12. Present: 17 parents and two teachers.')
for head, text in [
    ('Playground', 'The sandpit has no shade in the afternoon. The parents agree to buy an awning. The budget is 600 euros. The caretaker checks if the wall can carry the brackets.'),
    ('Spring fair', 'The spring fair takes place on Saturday 21 March from 11:00 to 16:00. Class 3 runs the cake stall, class 4 organises the games. Helpers for setting up are still needed from 9:00.'),
    ('Summer party', 'The date is 26 June. If it rains, the party moves to the hall.')]:
    body += p('Head', head) + p('Body', text)
body += p('Head', 'Tasks') + tasks + p('Body', 'The next meeting is on 15 April 2026 at 19:00.')
named = (style('Title', '', 'fo:font-size="18pt" fo:font-weight="bold"') + style('Head', 'fo:margin-top="0.5cm" fo:keep-with-next="always"', 'fo:font-size="13pt" fo:font-weight="bold"')
         + style('Body', 'fo:margin-top="0.2cm" fo:line-height="120%"') + style('Cell') + style('Strip', 'fo:background-color="#e8eef2" fo:padding="0.15cm"', 'fo:font-size="10pt"'))
# The distances under test: header to text and text to footer
layout = page('Page', inner='<style:header-style><style:header-footer-properties fo:min-height="0cm" fo:margin-bottom="1.5cm"/></style:header-style>'
              '<style:footer-style><style:header-footer-properties fo:min-height="0cm" fo:margin-top="1cm"/></style:footer-style>')
bars = f'<style:header>{p("Strip", "Sampletown Primary School, parents’ council")}</style:header><style:footer>{p("Strip", "Sent to all parents on 16 January 2026")}</style:footer>'
save(target('odt'), odf('text', 'Minutes of the parents’ meeting', automatic, body, styles(named, layout, master('Standard', 'Page', bars))))
