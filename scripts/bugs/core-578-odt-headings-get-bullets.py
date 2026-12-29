#!/usr/bin/env python3
"""Handout on indoor plants (ODT) whose heading styles name an empty list style, as Writer does for headings without numbers."""
from office import FONTS, odf, save, target


def p(style, *lines):
    return ''.join(f'<text:p text:style-name="{style}">{t}</text:p>' for t in lines)


def h(level, text):
    return f'<text:h text:style-name="Heading_20_{level}" text:outline-level="{level}">{text}</text:h>'


body = (
    h(1, 'Looking after the plants in the library')
    + p('Body', 'Thank you for taking over the plants while the team is away. The round takes about half an hour and is due every Tuesday and Friday.')
    + h(2, 'Watering')
    + p('Body', 'Push a finger into the soil. If the first two centimetres are dry, the plant needs water. Use the green can from the kitchen, one filling is enough for four large pots.',
        'The cactuses on the window sill get water only on the first Tuesday of the month.')
    + h(2, 'Light and temperature')
    + p('Body', 'Turn the ferns by a quarter each week so that they grow evenly. Keep the blinds on the south side half closed from 11:00 to 15:00.')
    + h(3, 'In frosty weather')
    + p('Body', 'Do not open the windows above the plants. Move the lemon tree away from the entrance when it is below 5 degrees outside.')
    + h(2, 'Pests')
    + p('Body', 'Sticky leaves or small webs are a sign of insects. Put the plant into the back office and write to plants@example.org, please do not spray anything yourself.')
    + h(2, 'Who to ask')
    + p('Body', 'Alice Example is on 01632 960 321 on weekdays from 9:00 to 12:00.'))


def style(name, para='', text=''):
    return (f'<style:style style:name="{name}" style:family="paragraph" style:parent-style-name="Standard">'
            f'<style:paragraph-properties {para}/><style:text-properties {text}/></style:style>')


# Chapter numbering as Writer always stores it, here without any number format
OUTLINE = '<text:outline-style style:name="Outline">' + ''.join(
    f'<text:outline-level-style text:level="{n}" style:num-format=""><style:list-level-properties text:list-level-position-and-space-mode="label-alignment">'
    '<style:list-level-label-alignment text:label-followed-by="listtab"/></style:list-level-properties></text:outline-level-style>' for n in range(1, 11)) + '</text:outline-style>'


def heading(level, size):
    """style:list-style-name="" says: no list, although headings have an outline level"""
    return (f'<style:style style:name="Heading_20_{level}" style:display-name="Heading {level}" style:family="paragraph" style:parent-style-name="Standard" '
            f'style:next-style-name="Body" style:default-outline-level="{level}" style:list-style-name="">'
            '<style:paragraph-properties fo:margin-top="0.5cm" fo:margin-bottom="0.1cm" fo:keep-with-next="always"/>'
            f'<style:text-properties fo:font-size="{size}pt" fo:font-weight="bold" fo:color="#2f6b3a"/></style:style>')


styles = (
    FONTS + '<office:styles><style:default-style style:family="paragraph"><style:text-properties style:font-name="Liberation Sans" fo:font-size="11pt" fo:language="en" fo:country="GB"/></style:default-style>'
    '<style:style style:name="Standard" style:family="paragraph"/>'
    + heading(1, 20) + heading(2, 14) + heading(3, 12) + style('Body', 'fo:margin-top="0.15cm" fo:line-height="120%"')
    + OUTLINE + '</office:styles><office:automatic-styles><style:page-layout style:name="Page"><style:page-layout-properties fo:page-width="21cm" fo:page-height="29.7cm" '
    'fo:margin-top="2cm" fo:margin-bottom="2cm" fo:margin-left="2.5cm" fo:margin-right="2.5cm"/></style:page-layout></office:automatic-styles>'
    '<office:master-styles><style:master-page style:name="Standard" style:page-layout-name="Page"/></office:master-styles>')

save(target('odt'), odf('text', 'Looking after the plants in the library', '', body, styles))
