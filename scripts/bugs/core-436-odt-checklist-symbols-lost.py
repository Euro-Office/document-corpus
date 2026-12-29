#!/usr/bin/env python3
"""Result of a bicycle inspection (ODT). The bullets of the lists are symbols: check mark, cross and arrow."""
from office import FONTS, odf, save, target


def p(style, *lines):
    return ''.join(f'<text:p text:style-name="{style}">{t}</text:p>' for t in lines)


def bullets(style, *lines):
    return f'<text:list text:style-name="{style}">' + ''.join(f'<text:list-item>{p("Item", t)}</text:list-item>' for t in lines) + '</text:list>'


body = (
    p('Title', 'Bicycle inspection') + p('Body', 'Customer: Bob Example. Bicycle: blue city bike, 28 inch, frame number EX 20417. Date: 15 January 2026.')
    + p('Subhead', 'In order') + bullets('Passed', 'Frame and fork: no cracks', 'Front brake: pads 3 mm', 'Chain: measured, wear 0.4 percent', 'Gears: shift cleanly, cable replaced last year', 'Bell and reflectors')
    + p('Subhead', 'Not in order') + bullets('Failed', 'Rear brake: pads worn down to 0.5 mm', 'Rear light: no contact, cable is broken', 'Front tyre: cracks on the side')
    + p('Subhead', 'What we suggest') + bullets('Todo', 'New brake pads at the back, 18.50 euros with fitting', 'New cable for the rear light, 12.00 euros', 'New front tyre and tube, 34.90 euros')
    + p('Body', 'The bicycle should not be used in traffic until the rear brake and the light are repaired. The work takes one day. Please call 01632 960 654 or write to workshop@example.org '
        'and tell us which of the three jobs we should do.', 'Legend: a check mark means tested and fine, a cross means repair needed.'))


def symbols(name, char, colour):
    return (f'<style:style style:name="{name}Symbol" style:family="text"><style:text-properties style:font-name="OpenSymbol" fo:color="{colour}"/></style:style>'
            f'<text:list-style style:name="{name}"><text:list-level-style-bullet text:level="1" text:style-name="{name}Symbol" text:bullet-char="{char}">'
            '<style:list-level-properties text:list-level-position-and-space-mode="label-alignment"><style:list-level-label-alignment text:label-followed-by="listtab" '
            'text:list-tab-stop-position="1.2cm" fo:text-indent="-0.7cm" fo:margin-left="1.2cm"/></style:list-level-properties>'
            '<style:text-properties style:font-name="OpenSymbol"/></text:list-level-style-bullet></text:list-style>')


automatic = symbols('Passed', '\u2714', '#2e7d32') + symbols('Failed', '\u2717', '#c62828') + symbols('Todo', '\u27a2', '#37474f')


def style(name, para='', text=''):
    return (f'<style:style style:name="{name}" style:family="paragraph" style:parent-style-name="Standard">'
            f'<style:paragraph-properties {para}/><style:text-properties {text}/></style:style>')


fonts = FONTS.replace('</office:font-face-decls>', '<style:font-face style:name="OpenSymbol" svg:font-family="OpenSymbol" style:font-charset="x-symbol"/></office:font-face-decls>')
styles = (
    fonts + '<office:styles><style:default-style style:family="paragraph"><style:text-properties style:font-name="Liberation Sans" fo:font-size="11pt" fo:language="en" fo:country="GB"/></style:default-style>'
    '<style:style style:name="Standard" style:family="paragraph"/>'
    + style('Title', '', 'fo:font-size="20pt" fo:font-weight="bold"') + style('Subhead', 'fo:margin-top="0.6cm" fo:margin-bottom="0.1cm"', 'fo:font-size="13pt" fo:font-weight="bold"')
    + style('Body', 'fo:margin-top="0.4cm" fo:line-height="120%"') + style('Item', 'fo:margin-top="0.1cm"')
    + '</office:styles><office:automatic-styles><style:page-layout style:name="Page"><style:page-layout-properties fo:page-width="21cm" fo:page-height="29.7cm" '
    'fo:margin-top="2cm" fo:margin-bottom="2cm" fo:margin-left="2.5cm" fo:margin-right="2.5cm"/></style:page-layout></office:automatic-styles>'
    '<office:master-styles><style:master-page style:name="Standard" style:page-layout-name="Page"/></office:master-styles>')

files = odf('text', 'Bicycle inspection', automatic, body, styles)
files['content.xml'] = files['content.xml'].replace(FONTS, fonts)
save(target('odt'), files)
