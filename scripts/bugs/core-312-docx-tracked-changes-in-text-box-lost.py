#!/usr/bin/env python3
"""Programme leaflet (DOCX) with tracked changes in the text and in two old VML text boxes."""
from office import REL, W, XML, escape, ooxml, rels, save, target


def r(text, rpr=''):
    return f'<w:r><w:rPr>{rpr}</w:rPr><w:t xml:space="preserve">{escape(text)}</w:t></w:r>'


def p(content, style='BodyText', extra=''):
    """content: plain text, or runs"""
    ppr = (f'<w:pStyle w:val="{style}"/>' if style else '') + extra
    return f'<w:p><w:pPr>{ppr}</w:pPr>{content if content.startswith("<") else r(content) if content else ""}</w:p>'


def section(refs='', kind='', size='<w:pgSz w:w="11906" w:h="16838"/>'):
    return (f'<w:sectPr>{refs}' + (f'<w:type w:val="{kind}"/>' if kind else '') + size +
            '<w:pgMar w:top="1418" w:right="1418" w:bottom="1134" w:left="1418" w:header="709" w:footer="709" w:gutter="0"/></w:sectPr>')


def style(sid, name, ppr='', rpr='', base='Normal'):
    return (f'<w:style w:type="paragraph" w:styleId="{sid}"><w:name w:val="{name}"/><w:basedOn w:val="{base}"/>'
            f'<w:pPr>{ppr}</w:pPr><w:rPr>{rpr}</w:rPr></w:style>')


def document(title, body, named='', parts={}, extra_ns='', compat='<w:doNotUseHTMLParagraphAutoSpacing/>', fonts='w:ascii="Liberation Sans" w:hAnsi="Liberation Sans" w:cs="Liberation Sans"'):
    """parts: {name in word/: (type, inner XML)}, the relationship id is the name without .xml"""
    tight = '<w:spacing w:before="0" w:after="0"/>'
    ns = f'xmlns:w="{W}" xmlns:r="{REL}"{extra_ns}'
    styles = (f'<w:styles {ns}><w:docDefaults><w:rPrDefault><w:rPr><w:rFonts {fonts}/><w:sz w:val="22"/><w:lang w:val="en-GB"/></w:rPr></w:rPrDefault>'
              '<w:pPrDefault/></w:docDefaults>'
              '<w:style w:type="paragraph" w:default="1" w:styleId="Normal"><w:name w:val="Normal"/></w:style>'
              + style('BodyText', 'Body Text', '<w:spacing w:after="140" w:line="276" w:lineRule="auto"/>') + style('Title', 'Title', '<w:spacing w:after="200"/>', '<w:b/><w:color w:val="2B4A5E"/><w:sz w:val="40"/>')
              + style('Heading1', 'heading 1', '<w:keepNext/><w:spacing w:before="240" w:after="80"/><w:outlineLvl w:val="0"/>', '<w:b/><w:color w:val="2B4A5E"/><w:sz w:val="27"/>')
              + style('TableText', 'Table Text', tight, '<w:sz w:val="20"/>') + style('TableHead', 'Table Head', '', '<w:b/>', 'TableText') + named + '</w:styles>')
    settings = f'<w:settings {ns}><w:compat>{compat}<w:compatSetting w:name="compatibilityMode" w:uri="http://schemas.microsoft.com/office/word" w:val="15"/></w:compat></w:settings>'
    files = {'document.xml': ('document.main', f'<w:document {ns}><w:body>{body}</w:body></w:document>'), 'styles.xml': ('styles', styles), 'settings.xml': ('settings', settings)} | parts
    return ooxml('word/document.xml', title, {f'word/{n}': f'officedocument.wordprocessingml.{t}+xml' for n, (t, _) in files.items()},
                 {f'word/{n}': XML + x for n, (_, x) in files.items()}
                 | {'word/_rels/document.xml.rels': rels(*((n[:-4], t, n) for n, (t, _) in files.items() if n != 'document.xml'))})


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
