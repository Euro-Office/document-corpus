#!/usr/bin/env python3
"""Phrase sheet for a trip to Japan (ODT): the pronunciation stands as ruby text above the Japanese words."""
from office import FONTS, odf, save, target


def p(style, *lines):
    return ''.join(f'<text:p text:style-name="{style}">{t}</text:p>' for t in lines)


def ruby(base, reading):
    return f'<text:ruby text:style-name="Reading"><text:ruby-base>{base}</text:ruby-base><text:ruby-text>{reading}</text:ruby-text></text:ruby>'


SIGNS = [(ruby('iriguchi', 'ee-ree-goo-chee'), 'Entrance'), (ruby('deguchi', 'deh-goo-chee'), 'Exit'), (ruby('eki', 'eh-kee'), 'Railway station'),
         (ruby('kippu', 'keep-poo'), 'Ticket'), (ruby('mizu', 'mee-zoo') + ' or ' + ruby('omizu', 'oh-mee-zoo'), 'Water')]
row = lambda name, *cells: '<table:table-row>' + ''.join(
    f'<table:table-cell table:style-name="Cell" office:value-type="string">{p(s, c)}</table:table-cell>' for s, c in zip(name, cells)) + '</table:table-row>'
body = (
    p('Title', 'Japanese for the trip in April') + p('Body', 'Handout for the travel group of the Sampletown evening school. The small text above a word shows how to say it.')
    + p('Subhead', 'Signs you will see')
    + '<table:table table:name="Signs" table:style-name="Table"><table:table-column table:style-name="Col" table:number-columns-repeated="2"/>'
    + row(('Head', 'Head'), 'Sign', 'Meaning') + ''.join(row(('Japanese', 'Value'), *s) for s in SIGNS) + '</table:table>'
    + p('Subhead', 'Asking for the way')
    + p('Japanese', ruby('Sumimasen', 'soo-mee-mah-sen') + ', ' + ruby('Ueno-eki', 'oo-eh-noh eh-kee') + ' wa ' + ruby('doko', 'doh-koh') + ' desu ka?') + p('Body', 'Excuse me, where is Ueno station?')
    + p('Japanese', ruby('Chizu', 'chee-zoo') + ' o ' + ruby('misete', 'mee-seh-teh') + ' kudasai.') + p('Body', 'Please show me the map.')
    + p('Subhead', 'Our first day')
    + p('Body', f'We meet at 9:00 in front of the hotel and take the train to {ruby("Ueno", "oo-eh-noh")}. Please learn the words for entrance and exit until then.', 'Questions: travel@example.org'))
automatic = (
    '<style:style style:name="Reading" style:family="ruby"><style:ruby-properties style:ruby-align="center" style:ruby-position="above"/></style:style>'
    '<style:style style:name="Table" style:family="table"><style:table-properties style:width="16cm" table:align="left"/></style:style>'
    '<style:style style:name="Col" style:family="table-column"><style:table-column-properties style:column-width="8cm"/></style:style>'
    '<style:style style:name="Cell" style:family="table-cell"><style:table-cell-properties fo:padding="0.12cm" fo:border="0.5pt solid #a33b3b" style:vertical-align="middle"/></style:style>')


def style(name, para='', text=''):
    return (f'<style:style style:name="{name}" style:family="paragraph" style:parent-style-name="Standard">'
            f'<style:paragraph-properties {para}/><style:text-properties {text}/></style:style>')


styles = (
    FONTS + '<office:styles><style:default-style style:family="paragraph"><style:text-properties style:font-name="Liberation Sans" fo:font-size="11pt" fo:language="en" fo:country="GB"/></style:default-style>'
    '<style:style style:name="Standard" style:family="paragraph"/>'
    + style('Title', '', 'fo:font-size="20pt" fo:font-weight="bold" fo:color="#a33b3b"') + style('Subhead', 'fo:margin-top="0.6cm" fo:margin-bottom="0.2cm"', 'fo:font-size="13pt" fo:font-weight="bold"')
    + style('Body', 'fo:margin-top="0.2cm" fo:line-height="120%"') + style('Japanese', 'fo:margin-top="0.2cm"', 'fo:font-size="13pt" fo:font-style="italic"')
    + style('Head', '', 'fo:font-weight="bold"') + style('Value')
    + '</office:styles><office:automatic-styles><style:page-layout style:name="Page"><style:page-layout-properties fo:page-width="21cm" fo:page-height="29.7cm" '
    'fo:margin-top="2cm" fo:margin-bottom="2cm" fo:margin-left="2.5cm" fo:margin-right="2.5cm"/></style:page-layout></office:automatic-styles>'
    '<office:master-styles><style:master-page style:name="Standard" style:page-layout-name="Page"/></office:master-styles>')

save(target('odt'), odf('text', 'Japanese for the trip in April', automatic, body, styles))
