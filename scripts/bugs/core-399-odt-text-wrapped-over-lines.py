#!/usr/bin/env python3
"""Rules of a swimming pool (ODT) from a generator that wraps and indents long paragraphs in content.xml."""
import textwrap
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



def wrapped(text, indent):
    """Lines of at most 70 characters, each on its own line of the XML file"""
    return '\n' + textwrap.fill(text, 70, initial_indent=indent, subsequent_indent=indent) + '\n'


body = p('Title', 'Rules for visitors')
for n, (head, text) in enumerate([
    ('Opening hours', 'The pool is open from Tuesday to Sunday between 8:00 and 21:00. The ticket office closes one hour earlier. On public holidays the pool opens at 10:00. '
     'During the school holidays the large pool is reserved for swimming courses every morning until 11:00.'),
    ('Before you swim', 'Please take a shower before you enter the water. Street shoes are not allowed beyond the changing rooms. Lockers take a coin of one euro, which you get back. '
     'Lockers are opened and emptied every evening after closing time.'),
    ('Children', 'Children under eight years may only use the pool together with an adult who can swim. The adult stays within reach of the child at all times. '
     'Inflatable toys are allowed in the shallow pool only.'),
    ('Safety', 'Do not run at the edge of the pool. Jump only from the marked starting blocks, and only when the water in front of you is free. '
     'Follow the instructions of the lifeguards. In an emergency press the red button next to the stairs.')]):
    # Half of the paragraphs are indented, the other half start at the beginning of the line
    body += p('Head', head) + p('Body', wrapped(text, '' if n % 2 else '      '))
body += p('Body', 'Sampletown Pool, 4 Lake Street, Sampletown, pool@example.org')
named = (style('Title', 'fo:margin-bottom="0.4cm"', 'fo:font-size="22pt" fo:font-weight="bold" fo:color="#1f5f8b"')
         + style('Head', 'fo:margin-top="0.6cm" fo:keep-with-next="always"', 'fo:font-size="13pt" fo:font-weight="bold" fo:color="#1f5f8b"')
         + style('Body', 'fo:margin-top="0.2cm" fo:line-height="120%"'))
save(target('odt'), odf('text', 'Rules for visitors', '', body, styles(named, page('Page'), master('Standard', 'Page'))))
