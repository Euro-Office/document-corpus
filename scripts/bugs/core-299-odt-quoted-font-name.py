#!/usr/bin/env python3
"""Sheet with network settings (ODT) whose addresses use a fixed-width font set as direct formatting, name in quotes."""
from odt import master, p, page, style, styles, table
from office import odf, save, target


def code(text):
    return f'<text:span text:style-name="Code">{text}</text:span>'


automatic, settings = table('Settings', [6, 10], [
    ('Setting', 'Value'), ('Network name', code('sampletown-guest')), ('Address of the printer', code('192.0.2.41')), ('Address of the file server', code('files.example.org')),
    ('Gateway', code('192.0.2.1')), ('Name server', code('192.0.2.53')), ('Serial number of the router', code('RT-0O1lI-88412-7'))])
body = (
    p('Title', 'Network settings for the meeting rooms') + p('Body', 'These settings are for the rooms on the second floor. Laptops of the staff get them automatically.') + settings
    + p('Head', 'Check the connection') + p('Body', 'Open a terminal and type the following command:') + p('Block', 'ping -c 3 files.example.org')
    + p('Body', 'The answer should show three lines that look like this:')
    + p('Block', '64 bytes from 192.0.2.40: icmp_seq=1 ttl=64 time=0.8 ms', '64 bytes from 192.0.2.40: icmp_seq=2 ttl=64 time=0.7 ms', '64 bytes from 192.0.2.40: icmp_seq=3 ttl=64 time=0.9 ms')
    + p('Body', 'If there is no answer, check the cable first. Then call the help desk at 01632 960 120.'))
mono = 'fo:font-family="\'DejaVu Sans Mono\'" fo:font-size="9.5pt"'
automatic += f'<style:style style:name="Code" style:family="text"><style:text-properties {mono}/></style:style>' + style('Block', 'fo:margin-left="0.8cm" fo:background-color="#eef2f4"', mono)
named = (style('Title', 'fo:margin-bottom="0.3cm"', 'fo:font-size="19pt" fo:font-weight="bold" fo:color="#34495e"') + style('Head', 'fo:margin-top="0.5cm"', 'fo:font-size="13pt" fo:font-weight="bold" fo:color="#34495e"')
         + style('Body', 'fo:margin-top="0.3cm" fo:margin-bottom="0.2cm"') + style('Cell'))
save(target('odt'), odf('text', 'Network settings for the meeting rooms', automatic, body, styles(named, page('Page'), master('Standard', 'Page'))))
