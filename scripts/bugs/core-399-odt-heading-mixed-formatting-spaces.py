#!/usr/bin/env python3
"""Programme of guided walks (ODT) whose headings mix bold, italic and coloured words."""
from odt import master, p, page, style, styles
from office import odf, save, target


def h(style, text, level=1):
    return f'<text:h text:style-name="{style}" text:outline-level="{level}">{text}</text:h>'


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
