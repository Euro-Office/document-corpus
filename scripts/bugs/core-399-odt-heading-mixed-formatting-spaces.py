#!/usr/bin/env python3
"""Programme of guided walks (ODT) whose headings mix bold, italic and coloured words."""
from office import FONTS, odf, save, target


def p(style, *lines):
    return ''.join(f'<text:p text:style-name="{style}">{t}</text:p>' for t in lines)


def h(style, text, level=1):
    return f'<text:h text:style-name="{style}" text:outline-level="{level}">{text}</text:h>'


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


WALKS = [
    ('Walk 1:', 'Riverside path', '(easy)', 'Saturday 7 March, 10:00, 5 km', 'We follow the river from the old bridge to the weir and return through the meadows. '
     'The path is level and suitable for pushchairs.'),
    ('Walk 2:', 'Quarry and viewpoint', '(moderate)', 'Sunday 22 March, 9:30, 9 km', 'A climb of 240 metres to the former quarry. From the top you can see the whole valley. '
     'Bring a packed lunch, there is no cafe on the way.'),
    ('Walk 3:', 'Night walk in the forest', '(easy)', 'Friday 10 April, 20:00, 4 km', 'Listen to owls and learn how animals find their way in the dark. Please bring a torch with a red light.'),
    ('Walk 4:', 'Two lakes', '(demanding)', 'Saturday 25 April, 8:00, 17 km', 'A full day around both lakes with two steep sections. Sturdy boots are required.'),
]
body = p('Title', 'Guided walks, spring 2026') + p('Body', 'All walks start at the car park in Mill Lane, Sampletown. Places are limited to 20 people per walk.')
for number, name, grade, when, text in WALKS:
    # One plain space between the formatted words, as word processors write it
    body += h('Heading_20_1', f'<text:span text:style-name="Number">{number}</text:span> <text:span text:style-name="Name">{name}</text:span> <text:span text:style-name="Grade">{grade}</text:span>')
    body += p('When', when) + p('Body', text)
body += p('Body', 'Register at walks@example.org or call 01632 960 145. The walks are free of charge, children under 12 need an adult with them.')


def span(name, props):
    return f'<style:style style:name="{name}" style:family="text"><style:text-properties {props}/></style:style>'


automatic = span('Number', 'fo:font-weight="bold"') + span('Name', 'fo:font-style="italic"') + span('Grade', 'fo:color="#a04000" fo:font-size="11pt"')
named = (style('Title', 'fo:margin-bottom="0.4cm"', 'fo:font-size="22pt" fo:font-weight="bold" fo:color="#2d5f3f"')
         + style('Heading_20_1', 'fo:margin-top="0.7cm" fo:keep-with-next="always"', 'fo:font-size="14pt" fo:color="#2d5f3f"', attrs='style:display-name="Heading 1" style:default-outline-level="1"')
         + style('When', 'fo:margin-top="0.1cm"', 'fo:font-weight="bold"') + style('Body', 'fo:margin-top="0.2cm" fo:line-height="120%"'))
save(target('odt'), odf('text', 'Guided walks, spring 2026', automatic, body, styles(named, page('Page'), master('Standard', 'Page'))))
