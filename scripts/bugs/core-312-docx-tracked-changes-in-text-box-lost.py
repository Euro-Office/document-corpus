#!/usr/bin/env python3
"""Programme leaflet (DOCX) with tracked changes in the text and in two old VML text boxes."""
from docx import document, p, r, section
from office import escape, save, target


def ins(n, text):
    return f'<w:ins w:id="{n}" w:author="Bob Example" w:date="2026-01-14T10:00:00Z">{r(text)}</w:ins>'


def cut(n, text):
    return f'<w:del w:id="{n}" w:author="Bob Example" w:date="2026-01-14T10:00:00Z"><w:r><w:delText xml:space="preserve">{escape(text)}</w:delText></w:r></w:del>'


def box(name, left, content):
    return ('<w:r><w:pict><v:shape id="' + name + f'" type="#_x0000_t202" style="position:absolute;margin-left:{left}pt;margin-top:26pt;width:210pt;height:120pt;z-index:{len(name)}" '
            f'fillcolor="#eaf1e4" strokecolor="#6b8e4e"><v:textbox><w:txbxContent>{content}</w:txbxContent></v:textbox></v:shape></w:pict></w:r>')


VML = ' xmlns:v="urn:schemas-microsoft-com:vml" xmlns:o="urn:schemas-microsoft-com:office:office"'
kind = '<w:r><w:pict><v:shapetype id="_x0000_t202" coordsize="21600,21600" o:spt="202" path="m,l,21600r21600,l21600,xe"><v:stroke joinstyle="miter"/><v:path gradientshapeok="t" o:connecttype="rect"/></v:shapetype></w:pict></w:r>'
morning = p('Morning', 'TableHead') + p(r('09:30 Bird walk, meet at the ') + cut(1, 'car park') + ins(2, 'north gate'), 'TableText') + p('11:00 Building nest boxes', 'TableText') + p(ins(3, '11:45 Coffee in the barn'), 'TableText')
afternoon = p('Afternoon', 'TableHead') + p('13:30 Pond life for children', 'TableText') + p(r('15:00 Guided tour with ') + cut(4, 'Alice') + ins(5, 'Carol') + r(' Example'), 'TableText') + p('16:30 End', 'TableText')
body = (
    p('Nature day at Sample Pond', 'Title')
    + p(r('Sunday, 17 May 2026. The entrance is free, a donation for the ') + cut(6, 'pond') + ins(7, 'reed beds') + r(' is welcome.'))
    + p(kind + box('morning', 0, morning) + box('afternoon', 232, afternoon) + r('Programme'), 'Heading1', '<w:spacing w:after="3000"/>')
    + p('Good to know', 'Heading1') + p('Wear boots, the path around the pond is wet in spring. Dogs have to stay on the lead because of the breeding birds.')
    + p('The bus stops at Sample Pond every hour. There are only a few parking spaces, please share a car if you can.')
    + p('Contact: nature@example.org') + section())
save(target('docx'), document('Nature day at Sample Pond', body, extra_ns=VML))
