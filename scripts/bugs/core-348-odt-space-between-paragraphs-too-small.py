#!/usr/bin/env python3
"""House rules of a youth hostel (ODT). Every paragraph has a space above and a space below, which add up."""
from office import FONTS, odf, save, target


def p(style, *lines):
    return ''.join(f'<text:p text:style-name="{style}">{t}</text:p>' for t in lines)


def style(name, para='', text='', parent='Standard', attrs=''):
    return (f'<style:style style:name="{name}" style:family="paragraph" style:parent-style-name="{parent}" {attrs}>'
            f'<style:paragraph-properties {para}/><style:text-properties {text}/></style:style>')


def page(name, attrs='', inner=''):
    return (f'<style:page-layout style:name="{name}"><style:page-layout-properties fo:page-width="21cm" fo:page-height="29.7cm" style:print-orientation="portrait" '
            f'fo:margin-top="2cm" fo:margin-bottom="2cm" fo:margin-left="2.5cm" fo:margin-right="2.5cm" {attrs}/>{inner}</style:page-layout>')


def master(name, layout, inner=''):
    return f'<style:master-page style:name="{name}" style:page-layout-name="{layout}">{inner}</style:master-page>'


def styles(named, layouts, masters, defaults=''):
    return (FONTS + f'<office:styles><style:default-style style:family="paragraph"><style:paragraph-properties {defaults}/><style:text-properties style:font-name="Liberation Sans" '
            'fo:font-size="11pt" fo:language="en" fo:country="GB"/></style:default-style><style:style style:name="Standard" style:family="paragraph"/>'
            f'{named}</office:styles><office:automatic-styles>{layouts}</office:automatic-styles><office:master-styles>{masters}</office:master-styles>')


RULES = [('Arrival', 'You can check in from 15:00 to 21:00. Please call us if you arrive later. The key also opens the front door.'),
         ('Quiet hours', 'Please be quiet from 22:00 to 07:00. The common room on the ground floor is open until midnight.'),
         ('Kitchen', 'Everybody can use the kitchen. Wash up right after your meal and put your name on food in the fridge.'),
         ('Bicycles', 'Bicycles stand in the shed behind the house. The code for the lock is on your room card.'),
         ('Smoking', 'Smoking is not allowed in the house. There is a covered place in the yard.'),
         ('Departure', 'Please leave the room by 10:00 and put the sheets into the basket in the corridor.')]
body = p('Title', 'Welcome to the Sampletown youth hostel') + ''.join(p('Head', h) + p('Body', t) for h, t in RULES) + p('Body', 'Have a good time! Alice Example and the team')
space = 'fo:margin-top="0.42cm" fo:margin-bottom="0.42cm"'
named = style('Title', space, 'fo:font-size="20pt" fo:font-weight="bold" fo:color="#1f5f7a"') + style('Head', space, 'fo:font-size="13pt" fo:font-weight="bold"') + style('Body', space + ' fo:line-height="120%"')
config = 'urn:oasis:names:tc:opendocument:xmlns:config:1.0'
settings = ('<?xml version="1.0" encoding="UTF-8"?>\n<office:document-settings xmlns:office="urn:oasis:names:tc:opendocument:xmlns:office:1.0" '
            f'xmlns:config="{config}" xmlns:ooo="http://openoffice.org/2004/office" office:version="1.3"><office:settings><config:config-item-set config:name="ooo:configuration-settings">'
            '<config:config-item config:name="AddParaTableSpacing" config:type="boolean">true</config:config-item></config:config-item-set></office:settings></office:document-settings>')
save(target('odt'), odf('text', 'House rules', '', body, styles(named, page('Page'), master('Standard', 'Page')), {'settings.xml': ('text/xml', settings)}))
