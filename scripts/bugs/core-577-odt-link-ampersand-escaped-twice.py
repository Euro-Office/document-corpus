#!/usr/bin/env python3
"""Link list for a photo course (ODT): several web addresses have more than one query parameter."""
from xml.sax.saxutils import escape, quoteattr
from office import FONTS, odf, save, target


def p(style, text):
    return f'<text:p text:style-name="{style}">{text}</text:p>'


def link(url, text=None):
    return f'<text:a xlink:type="simple" xlink:href={quoteattr(url)} text:style-name="Link">{escape(text or url)}</text:a>'


BASE = 'https://photo.example.org'
WEEKS = [
    ('12 January', 'Aperture and depth of field', BASE + '/lessons?week=1&topic=aperture'),
    ('19 January', 'Shutter speed and movement', BASE + '/lessons?week=2&topic=shutter'),
    ('26 January', 'Light in the evening', BASE + '/lessons?week=3&topic=light&level=2'),
    ('2 February', 'Portraits outdoors', BASE + '/lessons?week=4&topic=portrait'),
    ('9 February', 'Choosing and cropping', BASE + '/lessons?week=5&topic=editing&level=2')]
row = lambda name, *cells: '<table:table-row>' + ''.join(
    f'<table:table-cell table:style-name="{name}Cell" office:value-type="string">{p(name, c)}</table:table-cell>' for c in cells) + '</table:table-row>'
body = (
    p('Title', 'Evening course: photography for beginners') + p('Body', 'Mondays from 18:30 to 20:00, room 7 of the Sampletown adult education centre. '
      'Please read the lesson of the week before you come. Every link opens the page in English.')
    + '<table:table table:name="Lessons" table:style-name="Table"><table:table-column table:style-name="Col1"/><table:table-column table:style-name="Col2"/><table:table-column table:style-name="Col3"/>'
    + row('Head', 'Date', 'Topic', 'Lesson') + ''.join(row('Value', day, topic, link(url)) for day, topic, url in WEEKS) + '</table:table>'
    + p('Subhead', 'Your pictures')
    + p('Body', 'Upload up to three pictures per week with the ' + link(BASE + '/upload?course=117&term=spring', 'upload form')
        + '. You can look at the pictures of the group in the ' + link(BASE + '/gallery?course=117&sort=date&view=large', 'gallery') + '.')
    + p('Subhead', 'General information')
    + p('Body', 'Camera loan, room changes and the holiday calendar are on the ' + link(BASE + '/course', 'course page') + '. Questions go to '
        + link('mailto:photo@example.org', 'photo@example.org') + '.'))

box = 'fo:padding="0.12cm" fo:border-bottom="0.5pt solid #9a9a9a"'
col = lambda n, w: f'<style:style style:name="Col{n}" style:family="table-column"><style:table-column-properties style:column-width="{w}cm"/></style:style>'
automatic = (
    '<style:style style:name="Table" style:family="table"><style:table-properties style:width="17cm" fo:margin-top="0.4cm" table:align="left"/></style:style>'
    + col(1, 2.6) + col(2, 5) + col(3, 9.4)
    + f'<style:style style:name="ValueCell" style:family="table-cell"><style:table-cell-properties {box}/></style:style>'
    f'<style:style style:name="HeadCell" style:family="table-cell"><style:table-cell-properties {box} fo:background-color="#ececec"/></style:style>')


def style(name, para='', text=''):
    return (f'<style:style style:name="{name}" style:family="paragraph" style:parent-style-name="Standard">'
            f'<style:paragraph-properties {para}/><style:text-properties {text}/></style:style>')


styles = (
    FONTS + '<office:styles><style:default-style style:family="paragraph"><style:text-properties style:font-name="Liberation Sans" fo:font-size="11pt" fo:language="en" fo:country="GB"/></style:default-style>'
    '<style:style style:name="Standard" style:family="paragraph"/>'
    + style('Title', '', 'fo:font-size="18pt" fo:font-weight="bold"') + style('Subhead', 'fo:margin-top="0.6cm"', 'fo:font-size="13pt" fo:font-weight="bold"')
    + style('Body', 'fo:margin-top="0.3cm" fo:line-height="120%"') + style('Head', '', 'fo:font-weight="bold" fo:font-size="10pt"') + style('Value', '', 'fo:font-size="10pt"')
    + '<style:style style:name="Link" style:family="text"><style:text-properties fo:color="#0b5394" style:text-underline-style="solid" style:text-underline-width="auto" style:text-underline-color="font-color"/></style:style>'
    '</office:styles><office:automatic-styles><style:page-layout style:name="Page"><style:page-layout-properties fo:page-width="21cm" fo:page-height="29.7cm" '
    'fo:margin="2cm"/></style:page-layout></office:automatic-styles>'
    '<office:master-styles><style:master-page style:name="Standard" style:page-layout-name="Page"/></office:master-styles>')

save(target('odt'), odf('text', 'Photography for beginners: links', automatic, body, styles))
