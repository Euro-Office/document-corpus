#!/usr/bin/env python3
"""Morning routine of a swimming pool (ODT) with a three-level list that uses the older label width and position indents."""
from office import FONTS, odf, save, target


def p(style, text):
    return f'<text:p text:style-name="{style}">{text}</text:p>'


def items(*entries):
    """entries: text, or (text, nested entries)"""
    out = ''
    for e in entries:
        text, nested = (e, ()) if isinstance(e, str) else e
        out += f'<text:list-item>{p("Item", text)}' + (f'<text:list>{items(*nested)}</text:list>' if nested else '') + '</text:list-item>'
    return out


routine = items(
    ('Technical room, 6:00', (
        'Read the chlorine and pH display',
        ('Take a water sample from each pool', ('Main pool: at the deep end', 'Learner pool: next to the steps', 'Children\'s pool: at the overflow')),
        'Write the values into the log book')),
    ('Pool hall, 6:20', (
        'Remove the covers and hang them up to dry',
        ('Check the rescue equipment', ('Two poles and four rings on the wall', 'Defibrillator: green light is on')),
        'Rinse the floor around the pools')),
    ('Changing rooms, 6:40', ('Unlock the lockers', 'Fill up soap and paper', 'Switch on the hair dryers')),
    ('Entrance, 6:55', ('Start the till and the turnstile', 'Put out the board with today\'s course times', 'Open the doors at 7:00')))
body = (
    p('Title', 'Opening the swimming pool') + p('Body', 'For the early shift, valid from 15 January 2026. Two people are needed. Work through the list from top to bottom.')
    + f'<text:list text:style-name="Steps">{routine}</text:list>'
    + p('Body', 'Do not open the pool if the chlorine value is outside 0.3 to 0.6 mg/l or if a light on the control panel is red. Call the technician on 01632 960 456 first.'))


def level(n, fmt, suffix):
    # Each level adds its own space in front of the label to the left margin of the paragraph, which is 0 here
    return (f'<text:list-level-style-number text:level="{n}" style:num-format="{fmt}" style:num-suffix="{suffix}">'
            f'<style:list-level-properties text:space-before="{(n - 1) * 0.9:.1f}cm" text:min-label-width="0.8cm"/></text:list-level-style-number>')


automatic = '<style:style style:name="Item" style:family="paragraph" style:parent-style-name="Body" style:list-style-name="Steps"><style:paragraph-properties ' \
    'fo:margin-left="0cm" fo:margin-right="0cm" fo:text-indent="0cm" fo:margin-top="0.12cm" fo:margin-bottom="0cm" style:auto-text-indent="false"/></style:style>'
automatic += f'<text:list-style style:name="Steps">{level(1, "1", ".")}{level(2, "a", ")")}{level(3, "i", ".")}</text:list-style>'


def style(name, para='', text=''):
    return (f'<style:style style:name="{name}" style:family="paragraph" style:parent-style-name="Standard">'
            f'<style:paragraph-properties {para}/><style:text-properties {text}/></style:style>')


styles = (
    FONTS + '<office:styles><style:default-style style:family="paragraph"><style:text-properties style:font-name="Liberation Sans" fo:font-size="11pt" fo:language="en" fo:country="GB"/></style:default-style>'
    '<style:style style:name="Standard" style:family="paragraph"/>'
    + style('Title', 'fo:margin-bottom="0.3cm"', 'fo:font-size="20pt" fo:font-weight="bold" fo:color="#1b6a83"')
    + style('Body', 'fo:margin-top="0.3cm" fo:margin-bottom="0.3cm" fo:line-height="120%"')
    + '</office:styles><office:automatic-styles><style:page-layout style:name="Page"><style:page-layout-properties fo:page-width="21cm" fo:page-height="29.7cm" '
    'fo:margin-top="2cm" fo:margin-bottom="2cm" fo:margin-left="2.5cm" fo:margin-right="2.5cm"/></style:page-layout></office:automatic-styles>'
    '<office:master-styles><style:master-page style:name="Standard" style:page-layout-name="Page"/></office:master-styles>')

save(target('odt'), odf('text', 'Opening the swimming pool', automatic, body, styles))
