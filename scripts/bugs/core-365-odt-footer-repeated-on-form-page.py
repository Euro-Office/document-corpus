#!/usr/bin/env python3
"""Course information (ODT) with header and footer, followed by a registration form on a page style that has neither."""
from odt import master, p, page, style, styles, table
from office import odf, save, target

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
