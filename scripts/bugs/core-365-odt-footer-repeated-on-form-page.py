#!/usr/bin/env python3
"""Course information (ODT) with header and footer, followed by a registration form on a page style that has neither."""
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


automatic, courses = table('Courses', [6.5, 4.5, 2.5, 2.5], [
    ('Course', 'Day and time', 'Starts', 'Price'), ('Pottery for beginners', 'Monday, 18:00', '2 March', '95 euros'), ('Bicycle repair', 'Tuesday, 17:30', '3 March', '40 euros'),
    ('Bread baking', 'Thursday, 18:30', '5 March', '65 euros'), ('Sewing: from pattern to skirt', 'Saturday, 10:00', '7 March', '110 euros')])
auto_form, form = table('Form', [5.5, 10.5], [('Please fill in', 'Your entry')] + [(x, '') for x in ('Name', 'Street and number', 'Postcode and town', 'Phone', 'Email', 'Course')])
body = (
    p('Title', 'Evening courses, spring 2026')
    + p('Body', 'All courses take place in the workshop building in Mill Lane. Tools are provided. Material is included in the price unless stated otherwise.')
    + courses + p('Head', 'How to register')
    + p('Body', 'Fill in the form on the next page and hand it in at the office, or send a photo of it to courses@example.org. You get a confirmation within three days.',
        'You can cancel free of charge up to 14 days before the first evening. After that we charge half of the price.')
    + p('FormStart', 'Registration form') + p('Body', 'Keep this page free of other notes. The office scans it.') + form
    + p('Body', 'Date and signature: ____________________________________'))
automatic += auto_form + style('FormStart', 'fo:break-before="page"', parent='Title', attrs='style:master-page-name="Form"')
named = (style('Title', 'fo:margin-bottom="0.3cm"', 'fo:font-size="20pt" fo:font-weight="bold" fo:color="#7a3b69"') + style('Head', 'fo:margin-top="0.5cm"', 'fo:font-size="13pt" fo:font-weight="bold" fo:color="#7a3b69"')
         + style('Body', 'fo:margin-top="0.3cm" fo:line-height="120%"') + style('Cell') + style('Strip', 'fo:background-color="#efe4ec" fo:padding="0.15cm"', 'fo:font-size="10pt"'))
layouts = page('Text', inner='<style:header-style><style:header-footer-properties svg:height="1.2cm" fo:margin-bottom="0cm"/></style:header-style>'
               '<style:footer-style><style:header-footer-properties svg:height="1.2cm" fo:margin-top="0cm"/></style:footer-style>') + page('FormPage')
bars = f'<style:header>{p("Strip", "Sampletown Evening School")}</style:header><style:footer>{p("Strip", "Office hours: Monday to Thursday, 15:00 to 19:00, phone 01632 960 177")}</style:footer>'
save(target('odt'), odf('text', 'Evening courses, spring 2026', automatic, body, styles(named, layouts, master('Standard', 'Text', bars) + master('Form', 'FormPage'))))
