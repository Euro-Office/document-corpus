#!/usr/bin/env python3
"""Newsletter of a cycling group (ODT). Its web links open in a new window (target frame "_blank")."""
from office import FONTS, odf, save, target


def p(style, *lines):
    return ''.join(f'<text:p text:style-name="{style}">{t}</text:p>' for t in lines)


def style(name, para='', text='', parent='Standard', attrs=''):
    return (f'<style:style style:name="{name}" style:family="paragraph" style:parent-style-name="{parent}" {attrs}>'
            f'<style:paragraph-properties {para}/><style:text-properties {text}/></style:style>')


def page(name, attrs='', inner=''):
    return (f'<style:page-layout style:name="{name}"><style:page-layout-properties fo:page-width="21cm" fo:page-height="29.7cm" style:print-orientation="portrait" '
            f'fo:margin-top="2cm" fo:margin-bottom="2cm" fo:margin-left="2.5cm" fo:margin-right="2.5cm" {attrs}/>{inner}</style:page-layout>')


def master(name, layout, inner=''):
    return f'<style:master-page style:name="{name}" style:page-layout-name="{layout}">{inner}</style:master-page>'


def styles(named, layouts, masters, defaults=''):
    return (FONTS + f'<office:styles><style:default-style style:family="paragraph"><style:paragraph-properties {defaults}/><style:text-properties style:font-name="Liberation Sans" '
            'fo:font-size="11pt" fo:language="en" fo:country="GB"/></style:default-style><style:style style:name="Standard" style:family="paragraph"/>'
            f'{named}</office:styles><office:automatic-styles>{layouts}</office:automatic-styles><office:master-styles>{masters}</office:master-styles>')


def link(url, text):
    return f'<text:a xlink:type="simple" xlink:href="{url}" office:target-frame-name="_blank" xlink:show="new" text:style-name="Link">{text}</text:a>'


body = (
    p('Title', 'Sampletown cyclists, newsletter January 2026')
    + p('Head', 'First ride of the year')
    + p('Body', 'We meet on Sunday, 18 January, at 10:00 at the old water tower. The route is 32 km long and mostly flat. '
        f'The {link("https://www.example.org/rides/water-tower", "route description")} has a map and the height profile. If the roads are icy, we will walk instead.')
    + p('Head', 'Repair evening')
    + p('Body', 'Carol Example shows how to change a chain and adjust the brakes. Bring your bike and old clothes. The evening is free, but there is only room for twelve people. '
        f'Please {link("https://www.example.org/repair/register", "register online")} by 23 January.')
    + p('Head', 'Counting station at the bridge')
    + p('Body', 'The new counter at the river bridge has registered 41,200 bikes since October. '
        f'You can see the {link("https://www.example.com/counter/river-bridge", "daily numbers")} on the pages of the town.')
    + p('Head', 'Contact')
    + p('Body', 'Do you have a story or a photo for the next issue? Send it to Dave Example by 10 February. The newsletter comes out four times a year.'))
named = (style('Title', '', 'fo:font-size="19pt" fo:font-weight="bold" fo:color="#1d6b4f"') + style('Head', 'fo:margin-top="0.7cm"', 'fo:font-size="13pt" fo:font-weight="bold"')
         + style('Body', 'fo:margin-top="0.25cm" fo:line-height="125%"')
         + '<style:style style:name="Link" style:family="text"><style:text-properties fo:color="#0b5cad" style:text-underline-style="solid" style:text-underline-width="auto" style:text-underline-color="font-color"/></style:style>')
save(target('odt'), odf('text', 'Newsletter January 2026', '', body, styles(named, page('Page'), master('Standard', 'Page'))))
