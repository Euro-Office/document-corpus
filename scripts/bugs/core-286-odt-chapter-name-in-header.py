#!/usr/bin/env python3
"""Handbook for volunteers (ODT) that shows the name of the current chapter in the page header."""
from office import FONTS, odf, save, target


def p(style, *lines):
    return ''.join(f'<text:p text:style-name="{style}">{t}</text:p>' for t in lines)


def h(style, text, level=1):
    return f'<text:h text:style-name="{style}" text:outline-level="{level}">{text}</text:h>'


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


body = ''
for n, (chapter, texts) in enumerate([
    ('Your first day', ['Welcome to the animal shelter. Please come to the office first. You get a key for a locker, a badge and a pair of gloves.',
                        'A member of the team shows you the buildings and introduces you to the others. After that you help with the morning feeding.',
                        'Wear old clothes and closed shoes. There is a washing machine next to the changing room.']),
    ('Walking the dogs', ['Every dog has a card at its door. It tells you how long the walk should be and whether the dog gets along with others.',
                          'Always use the lead with the red handle. Do not let a dog off the lead, not even in the fenced area behind the barn.',
                          'Write the time and anything unusual on the card when you are back. Tell the office at once if a dog is hurt.'])]):
    body += h('Chapter' if n else 'Heading_20_1', chapter) + p('Body', *texts)
automatic = style('Chapter', 'fo:break-before="page"', parent='Heading_20_1')
named = (style('Heading_20_1', 'fo:margin-top="0.4cm" fo:margin-bottom="0.3cm"', 'fo:font-size="18pt" fo:font-weight="bold" fo:color="#8a4b08"', attrs='style:display-name="Heading 1" style:default-outline-level="1"')
         + style('Body', 'fo:margin-top="0.3cm" fo:line-height="130%"') + style('Strip', 'fo:border-bottom="0.75pt solid #8a4b08"', 'fo:font-size="10pt"'))
layout = page('Page', inner='<style:header-style><style:header-footer-properties svg:height="1.2cm" fo:margin-bottom="0cm"/></style:header-style>')
chapter = '<text:chapter text:display="name" text:outline-level="1">Your first day</text:chapter>'
header = f'<style:header>{p("Strip", f"Handbook for volunteers, chapter: {chapter}")}</style:header>'
save(target('odt'), odf('text', 'Handbook for volunteers', automatic, body, styles(named, layout, master('Standard', 'Page', header))))
