#!/usr/bin/env python3
"""Operating instructions (ODT): chapters are numbered, the headings below them are not."""
from odt import master, p, page, style, styles
from office import odf, save, target


def h(style, text, level=1):
    return f'<text:h text:style-name="{style}" text:outline-level="{level}">{text}</text:h>'


body = p('Title', 'Coffee machine in the staff kitchen')
for chapter, parts in [
    ('Safety', [('Hot parts', 'The steam pipe and the cup shelf get hot. Do not touch them while the machine is on.'),
                ('Power supply', 'Unplug the machine before you clean it. Never pull the cable.')]),
    ('Daily use', [('Switching on', 'Fill the tank up to the mark and press the green button. The machine is ready when the light stops flashing, after about two minutes.'),
                   ('Making coffee', 'Put a cup under the outlet and choose the size. Chapter 3 tells you what to do when a red light comes on.')]),
    ('Cleaning', [('Every evening', 'Empty the drip tray and the grounds container. Rinse both with warm water.'),
                  ('Once a month', 'Run the descaling programme with one tablet. It takes 25 minutes. Write the date on the list next to the machine.')])]:
    body += h('Heading_20_1', chapter)
    for head, text in parts:
        body += h('Heading_20_2', head, 2) + p('Body', text)
body += p('Body', 'Problems with the machine: Bob Example, extension 214.')

named = (style('Title', 'fo:margin-bottom="0.4cm"', 'fo:font-size="20pt" fo:font-weight="bold"')
         + style('Heading_20_1', 'fo:margin-top="0.7cm" fo:keep-with-next="always"', 'fo:font-size="16pt" fo:font-weight="bold" fo:color="#5d4037"', attrs='style:display-name="Heading 1" style:default-outline-level="1"')
         + style('Heading_20_2', 'fo:margin-top="0.4cm" fo:keep-with-next="always"', 'fo:font-size="12pt" fo:font-weight="bold"', attrs='style:display-name="Heading 2" style:default-outline-level="2"')
         + style('Body', 'fo:margin-top="0.15cm" fo:line-height="120%"')
         # Only level 1 has a number format
         + '<text:outline-style style:name="Outline">' + ''.join(
             f'<text:outline-level-style text:level="{n}" style:num-format="{"1" if n == 1 else ""}"><style:list-level-properties text:list-level-position-and-space-mode="label-alignment">'
             '<style:list-level-label-alignment text:label-followed-by="space"/></style:list-level-properties></text:outline-level-style>' for n in range(1, 11)) + '</text:outline-style>')
save(target('odt'), odf('text', 'Coffee machine in the staff kitchen', '', body, styles(named, page('Page'), master('Standard', 'Page'))))
