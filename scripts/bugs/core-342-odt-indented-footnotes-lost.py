#!/usr/bin/env python3
"""Article about a railway line (ODT) with three footnotes. The generator indents the XML inside the notes."""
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



def note(number, *paragraphs):
    lines = ''.join(f'\n        {p("Footnote", t)}' for t in paragraphs)
    return (f'<text:note text:id="ftn{number}" text:note-class="footnote"><text:note-citation>{number}</text:note-citation>'
            f'<text:note-body>{lines}\n      </text:note-body></text:note>')


body = (
    p('Title', 'The branch line to Upper Sampletown')
    + p('Body', 'The branch line opened in May 1897. It was 11.4 kilometres long and had four stations.' + note(1, 'The halt at the brickworks was added in 1903 and is not counted here.')
        + ' The journey took 31 minutes, less than half of the time the mail coach needed.',
        'Most of the income came from freight. In 1912 the line carried 48,000 tonnes of bricks and timber.' + note(2, 'Figures from the yearly report of the line for 1912, page 7.',
        'The report for 1913 gives 46,500 tonnes for the same year. The difference was never explained.')
        + ' Passenger numbers were highest in the summer, when people from the town visited the lakes.')
    + p('Head', 'Decline and closure')
    + p('Body', 'The brickworks closed in 1954 and the line lost its most important customer. Buses took over the passengers a few years later.',
        'The last train ran on 28 September 1963.' + note(3, 'A special train for railway friends followed on 6 October 1963.') + ' The rails were removed two years later.',
        'Today a cycle path follows the route. Two station buildings are still standing, one of them is used as a kindergarten.')
    + p('Body', 'Text: Carol Example, January 2026'))
named = (style('Title', 'fo:margin-bottom="0.4cm"', 'fo:font-size="20pt" fo:font-weight="bold" fo:color="#6b2d1f"') + style('Head', 'fo:margin-top="0.6cm"', 'fo:font-size="13pt" fo:font-weight="bold" fo:color="#6b2d1f"')
         + style('Body', 'fo:margin-top="0.3cm" fo:line-height="130%"') + style('Footnote', '', 'fo:font-size="9pt"')
         + '<style:style style:name="Footnote_20_anchor" style:display-name="Footnote anchor" style:family="text"><style:text-properties style:text-position="super 58%"/></style:style>'
         '<text:notes-configuration text:note-class="footnote" text:citation-style-name="Footnote_20_anchor" text:citation-body-style-name="Footnote_20_anchor" style:num-format="1" text:start-value="0" text:footnotes-position="page" text:start-numbering-at="document"/>')
save(target('odt'), odf('text', 'The branch line to Upper Sampletown', '', body, styles(named, page('Page'), master('Standard', 'Page'))))
