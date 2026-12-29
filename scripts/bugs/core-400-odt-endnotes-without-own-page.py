#!/usr/bin/env python3
"""Article about the history of a bridge (ODT). Its sources are endnotes, which have a page of their own."""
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


notes = 0


def note(text):
    global notes
    notes += 1
    return (f'<text:note text:id="edn{notes}" text:note-class="endnote"><text:note-citation>{notes}</text:note-citation>'
            f'<text:note-body>{p("Endnote", "<text:s/>" + text)}</text:note-body></text:note>')


body = (
    p('Title', 'A bridge for Sampletown')
    + p('Body', 'For a long time, the only way across the river was a ferry. It carried people, carts and cattle, but not in winter, when the river froze.' + note('Alice Example: The ferry years. Sampletown 1998, page 14.'),
        'The town council discussed a bridge for the first time in 1871. The plan failed because nobody wanted to pay for it. Eleven years later, a flood destroyed the landing stage, and the council had to act.'
        + note('Minutes of the town council, 3 May 1882.'),
        'The first bridge was made of oak. It took 16 months to build and was opened with a market and a brass band. The toll was two pence for a person and six pence for a cart.'
        + note('Price board of the toll house, now at the library.'))
    + p('Head', 'From wood to steel')
    + p('Body', 'After thirty winters the wood was rotten. In 1913, the council ordered a steel bridge with a single span of 48 metres. The parts came by train and were riveted on site.'
        + note('Bob Example: Steel over water. Sampletown 2011, pages 30 to 41.'),
        'The steel bridge still stands. Since 1986 it has been open for pedestrians and bicycles only. It gets a new coat of paint every 15 years, always in the same green.'))
line = 'fo:border-bottom="0.5pt solid #8a9ba8" fo:padding-bottom="0.15cm"'
named = (style('Title', '', 'fo:font-size="22pt" fo:font-weight="bold" fo:color="#2f5d50"') + style('Head', 'fo:margin-top="0.8cm"', 'fo:font-size="14pt" fo:font-weight="bold"')
         + style('Body', 'fo:margin-top="0.35cm" fo:line-height="130%"') + style('Endnote', 'fo:margin-top="0.2cm"', 'fo:font-size="10pt"') + style('NotesHeader', line, 'fo:font-weight="bold"')
         + '<style:style style:name="NoteNumber" style:family="text"><style:text-properties style:text-position="super 58%"/></style:style>'
         '<text:notes-configuration text:note-class="endnote" text:default-style-name="Endnote" text:citation-body-style-name="NoteNumber" text:master-page-name="Endnote" style:num-format="1" text:start-value="0"/>')
header = '<style:header-style><style:header-footer-properties fo:min-height="0.8cm" fo:margin-bottom="0.5cm"/></style:header-style>'
save(target('odt'), odf('text', 'A bridge for Sampletown', '', body, styles(
    named, page('Page') + page('NotesPage', '', header), master('Standard', 'Page') + master('Endnote', 'NotesPage', f'<style:header>{p("NotesHeader", "Sources")}</style:header>'))))
