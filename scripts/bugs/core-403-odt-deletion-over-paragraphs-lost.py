#!/usr/bin/env python3
"""Job advertisement (ODT) with tracked changes; one deletion runs over several paragraphs."""
from office import FONTS, odf, save, target

INFO = '<office:change-info><dc:creator>Bob Example</dc:creator><dc:date>2026-01-15T09:00:00</dc:date></office:change-info>'


def p(style, *lines):
    return ''.join(f'<text:p text:style-name="{style}">{t}</text:p>' for t in lines)


def region(n, kind, content=''):
    return f'<text:changed-region xml:id="ct{n}" text:id="ct{n}"><text:{kind}>{INFO}{content}</text:{kind}></text:changed-region>'


body = (
    '<text:tracked-changes text:track-changes="true">'
    # Starts at the end of one paragraph and takes the next two with it
    + region(1, 'deletion', p('Body', ' You also work at the information desk on two evenings a week.', 'On Saturdays you help with the flea market in the entrance hall.',
                              'Every third month you order the office supplies.'))
    + region(2, 'insertion') + region(3, 'deletion', p('Body', '31 January')) + '</text:tracked-changes>'
    + p('Title', 'Library assistant, 20 hours a week') + p('Body', 'The town library of Sampletown is looking for an assistant from 1 April 2026. The position is permanent.')
    + p('Subhead', 'Your work')
    + p('Body', 'You check in returned books, put them back on the shelves and repair small damage.', 'You help visitors to find books and to use the self-service machines.<text:change text:change-id="ct1"/>',
        'You prepare the reading hour for children on Wednesday afternoon.')
    + p('Subhead', 'What you bring')
    + p('Body', 'You like books and people, and you stay friendly when it gets busy.',
        'You can lift boxes of up to 10 kg. <text:change-start text:change-id="ct2"/>Experience with library software is welcome but not needed.<text:change-end text:change-id="ct2"/>')
    + p('Subhead', 'What we offer')
    + p('Body', 'A small team, fixed working hours from Tuesday to Friday, 30 days of holiday and a ticket for buses and trains.')
    + p('Subhead', 'How to apply')
    + p('Body', 'Send a short letter and your CV as one file to jobs@example.org by <text:change text:change-id="ct3"/>13 February 2026. Alice Example answers questions on 01632 960 145.'))


def style(name, para='', text=''):
    return (f'<style:style style:name="{name}" style:family="paragraph" style:parent-style-name="Standard">'
            f'<style:paragraph-properties {para}/><style:text-properties {text}/></style:style>')


styles = (
    FONTS + '<office:styles><style:default-style style:family="paragraph"><style:text-properties style:font-name="Liberation Sans" fo:font-size="11pt" fo:language="en" fo:country="GB"/></style:default-style>'
    '<style:style style:name="Standard" style:family="paragraph"/>'
    + style('Title', '', 'fo:font-size="20pt" fo:font-weight="bold" fo:color="#5b3a78"') + style('Subhead', 'fo:margin-top="0.6cm" fo:keep-with-next="always"', 'fo:font-size="13pt" fo:font-weight="bold"')
    + style('Body', 'fo:margin-top="0.25cm" fo:line-height="120%"')
    + '</office:styles><office:automatic-styles><style:page-layout style:name="Page"><style:page-layout-properties fo:page-width="21cm" fo:page-height="29.7cm" '
    'fo:margin-top="2cm" fo:margin-bottom="2cm" fo:margin-left="2.5cm" fo:margin-right="2.5cm"/></style:page-layout></office:automatic-styles>'
    '<office:master-styles><style:master-page style:name="Standard" style:page-layout-name="Page"/></office:master-styles>')

save(target('odt'), odf('text', 'Library assistant: job advertisement', '', body, styles))
