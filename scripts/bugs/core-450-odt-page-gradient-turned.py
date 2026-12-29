#!/usr/bin/env python3
"""Programme of a summer concert (ODT) on a page with an evening sky gradient from top to bottom."""
from office import FONTS, odf, save, target


def p(style, *lines):
    return ''.join(f'<text:p text:style-name="{style}">{t}</text:p>' for t in lines)


PIECES = [('19:30', 'Welcome', 'Alice Example'), ('19:40', 'Three folk songs from the north', 'Children\'s choir'), ('20:00', 'Serenade for strings', 'Chamber group'),
          ('20:30', 'Break with drinks on the terrace', ''), ('21:00', 'Dances for wind quintet', 'Quintet of the evening school'), ('21:25', 'Night piece for piano', 'Bob Example'),
          ('21:40', 'Songs to sing along', 'Everyone')]
row = lambda t, what, who: '<table:table-row>' + ''.join(
    f'<table:table-cell table:style-name="Cell" office:value-type="string">{p(s, c)}</table:table-cell>' for s, c in (('Time', t), ('Piece', what), ('Who', who))) + '</table:table-row>'
body = (
    p('Title', 'Music in the park') + p('Subtitle', 'Summer concert, Friday, 26 June 2026')
    + '<table:table table:name="Programme" table:style-name="Table"><table:table-column table:style-name="Col1"/><table:table-column table:style-name="Col2"/><table:table-column table:style-name="Col2"/>'
    + ''.join(row(*r) for r in PIECES) + '</table:table>'
    + p('Body', 'The concert takes place on the lawn behind the town library. Chairs are set up, you are welcome to bring a blanket.',
        'Entry is free. We collect donations for new music stands at the exit.', 'If it rains, we play in the gym of the evening school, 3 Example Street. Look at concert.example.org from 16:00.'))
automatic = (
    '<style:style style:name="Table" style:family="table"><style:table-properties style:width="16cm" fo:margin-top="1cm" fo:margin-bottom="1cm" table:align="left"/></style:style>'
    '<style:style style:name="Col1" style:family="table-column"><style:table-column-properties style:column-width="2.4cm"/></style:style>'
    '<style:style style:name="Col2" style:family="table-column"><style:table-column-properties style:column-width="6.8cm"/></style:style>'
    '<style:style style:name="Cell" style:family="table-cell"><style:table-cell-properties fo:padding="0.2cm" fo:border-bottom="0.5pt solid #6d5a7d"/></style:style>')


def style(name, para='', text=''):
    return (f'<style:style style:name="{name}" style:family="paragraph" style:parent-style-name="Standard">'
            f'<style:paragraph-properties {para}/><style:text-properties {text}/></style:style>')


fill = 'draw:fill="gradient" draw:fill-gradient-name="Evening"'
styles = (
    FONTS + '<office:styles><draw:gradient draw:name="Evening" draw:style="linear" draw:start-color="#9db8e8" draw:end-color="#ffd9a0" draw:start-intensity="100%" '
    'draw:end-intensity="100%" draw:angle="0deg" draw:border="0%"/>'
    '<style:default-style style:family="paragraph"><style:text-properties style:font-name="Liberation Sans" fo:font-size="11pt" fo:language="en" fo:country="GB"/></style:default-style>'
    '<style:style style:name="Standard" style:family="paragraph"/>'
    + style('Title', 'fo:margin-top="1cm" fo:text-align="center"', 'fo:font-size="30pt" fo:font-weight="bold" fo:color="#35264a"')
    + style('Subtitle', 'fo:margin-top="0.2cm" fo:text-align="center"', 'fo:font-size="14pt" fo:color="#35264a"')
    + style('Body', 'fo:margin-top="0.4cm" fo:text-align="center" fo:line-height="120%"') + style('Time', '', 'fo:font-weight="bold"') + style('Piece') + style('Who', '', 'fo:font-style="italic"')
    + '</office:styles><office:automatic-styles><style:page-layout style:name="Page"><style:page-layout-properties fo:page-width="21cm" fo:page-height="29.7cm" '
    f'fo:margin-top="2cm" fo:margin-bottom="2cm" fo:margin-left="2.5cm" fo:margin-right="2.5cm" fo:background-color="#ffffff" {fill}/></style:page-layout>'
    f'<style:style style:name="Background" style:family="drawing-page"><style:drawing-page-properties draw:background-size="full" {fill}/></style:style></office:automatic-styles>'
    '<office:master-styles><style:master-page style:name="Standard" style:page-layout-name="Page" draw:style-name="Background"/></office:master-styles>')

save(target('odt'), odf('text', 'Music in the park', automatic, body, styles))
