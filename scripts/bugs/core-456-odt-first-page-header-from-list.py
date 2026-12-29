#!/usr/bin/env python3
"""Manual of a water pump (ODT). It starts with a numbered heading, and the first page has a header of its own."""
from office import FONTS, odf, save, target


def p(style, *lines):
    return ''.join(f'<text:p text:style-name="{style}">{t}</text:p>' for t in lines)


def chapter(n, text, style='Chapter'):
    return (f'<text:list text:style-name="Chapters" text:continue-numbering="{"true" if n > 1 else "false"}"><text:list-item>'
            f'<text:h text:style-name="{style}" text:outline-level="1">{text}</text:h></text:list-item></text:list>')


body = (
    # The page style of page 1 is named by the paragraph style of this heading, which is a list item
    chapter(1, 'Safety', 'FirstChapter')
    + p('Body', 'Read this manual before you connect the pump, and keep it. The pump may only be opened by an electrician.',
        'Pull the plug before you clean the filter, move the pump or reach into the water. Never lift the pump by the cable.',
        'The pump is made for clean water up to 35 degrees. It must not be used for drinking water, salt water or fuel.')
    + chapter(2, 'Before the first use')
    + p('Body', 'Check that the cable, the plug and the housing are not damaged. The box contains the pump, a hose connector, two hose clips and a spare filter.',
        'Screw the connector to the outlet and push the hose over it. Fasten the hose with a clip. Place the pump upright on a flat stone, at least 5 cm above the mud.')
    + chapter(3, 'Pumping')
    + p('Body', 'Lower the pump on a rope until it is covered by water. Plug it in. It takes up to 20 seconds until water comes out of the hose.',
        'The float switch stops the pump when the water is less than 12 cm deep, and starts it again at 30 cm.',
        'Stay within sight while the pump is running. Unplug it if the sound changes or if no more water comes out.')
    + chapter(4, 'Cleaning', 'BreakChapter')
    + p('Body', 'Clean the filter after every use and once a week when the pump runs all day. Turn the lower part to the left, take out the filter and rinse it with clear water.',
        'Rinse the pump with clean water for one minute if it has pumped muddy water.')
    + chapter(5, 'Winter')
    + p('Body', 'Water that freezes in the housing breaks it. Let all water run out, dry the pump and store it in a dry place above 0 degrees.')
    + chapter(6, 'Faults')
    + p('Body', 'The pump does not start: check the plug and the fuse, then lift the float switch by hand.',
        'The pump runs but there is no water: clean the filter and look for a bend in the hose.',
        'The pump stops after a few minutes: it is too hot. Unplug it and let it cool down for half an hour.',
        'Help is available at service@example.org or 01632 960 789.'))


def style(name, para='', text='', more='', parent='Standard'):
    return (f'<style:style style:name="{name}" style:family="paragraph" style:parent-style-name="{parent}" {more}>'
            f'<style:paragraph-properties {para}/><style:text-properties {text}/></style:style>')


automatic = (
    '<text:list-style style:name="Chapters"><text:list-level-style-number text:level="1" style:num-format="1"><style:list-level-properties '
    'text:list-level-position-and-space-mode="label-alignment"><style:list-level-label-alignment text:label-followed-by="listtab" text:list-tab-stop-position="0.8cm" '
    'fo:text-indent="-0.8cm" fo:margin-left="0.8cm"/></style:list-level-properties></text:list-level-style-number></text:list-style>'
    + style('FirstChapter', 'style:page-number="auto"', '', 'style:master-page-name="First_20_Page"', 'Chapter')
    + style('BreakChapter', 'fo:break-before="page"', '', '', 'Chapter'))
layout = ('<style:page-layout style:name="Page"><style:page-layout-properties fo:page-width="21cm" fo:page-height="29.7cm" fo:margin-top="1.5cm" fo:margin-bottom="1.5cm" '
          'fo:margin-left="2.5cm" fo:margin-right="2.5cm"/><style:header-style><style:header-footer-properties fo:min-height="1cm" fo:margin-bottom="0.8cm"/></style:header-style>'
          '<style:footer-style><style:header-footer-properties fo:min-height="0.8cm" fo:margin-top="0.5cm"/></style:footer-style></style:page-layout>')
styles = (
    FONTS + '<office:styles><style:default-style style:family="paragraph"><style:text-properties style:font-name="Liberation Sans" fo:font-size="11pt" fo:language="en" fo:country="GB"/></style:default-style>'
    '<style:style style:name="Standard" style:family="paragraph"/>'
    + style('Chapter', 'fo:margin-top="0.6cm" fo:margin-bottom="0.1cm" fo:keep-with-next="always"', 'fo:font-size="14pt" fo:font-weight="bold" fo:color="#0f5c7a"', 'style:default-outline-level="1"')
    + style('Body', 'fo:margin-top="0.25cm" fo:line-height="120%"')
    + style('Brand', 'fo:border-bottom="1.5pt solid #0f5c7a" fo:padding-bottom="0.15cm"', 'fo:font-size="18pt" fo:font-weight="bold" fo:color="#0f5c7a"')
    + style('Running', 'fo:border-bottom="0.5pt solid #888888" fo:padding-bottom="0.1cm"', 'fo:font-size="9pt" fo:color="#555555"')
    + style('Foot', 'fo:text-align="center"', 'fo:font-size="9pt" fo:color="#555555"')
    + f'</office:styles><office:automatic-styles>{layout}</office:automatic-styles>'
    '<office:master-styles><style:master-page style:name="Standard" style:page-layout-name="Page">'
    '<style:header><text:p text:style-name="Running">Pond pump EX-300, operating manual</text:p></style:header>'
    '<style:footer><text:p text:style-name="Foot">Page <text:page-number text:select-page="current">2</text:page-number></text:p></style:footer></style:master-page>'
    '<style:master-page style:name="First_20_Page" style:display-name="First Page" style:page-layout-name="Page" style:next-style-name="Standard">'
    '<style:header><text:p text:style-name="Brand">Pond pump EX-300: operating manual</text:p></style:header>'
    '<style:footer><text:p text:style-name="Foot">Example Pumps, 8 Mill Lane, Sampletown. Edition January 2026</text:p></style:footer></style:master-page></office:master-styles>')

save(target('odt'), odf('text', 'Pond pump EX-300: operating manual', automatic, body, styles))
