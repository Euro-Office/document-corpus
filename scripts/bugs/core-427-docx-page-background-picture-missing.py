#!/usr/bin/env python3
"""Invitation to a garden party (DOCX) with a picture as page background."""
from office import REL, W, XML, escape, ooxml, png, rels, save, target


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


def document(title, body, named='', parts={}, media={}, extra_ns='', compat='<w:doNotUseHTMLParagraphAutoSpacing/>', fonts='w:ascii="Liberation Sans" w:hAnsi="Liberation Sans" w:cs="Liberation Sans"'):
    """parts: {name in word/: (type, inner XML)}, the relationship id is the name without .xml. media: {name in word/media/: (id, content type, bytes)}"""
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
    files = ooxml('word/document.xml', title, {f'word/{n}': f'officedocument.wordprocessingml.{t}+xml' for n, (t, _) in files.items()},
                 {f'word/{n}': XML + x for n, (_, x) in files.items()}
                 | {'word/_rels/document.xml.rels': rels(*((n[:-4], t, n) for n, (t, _) in files.items() if n != 'document.xml'),
                                                         *((i, 'image', f'media/{n}') for n, (i, _, _) in media.items()))}
                 | {f'word/media/{n}': d for n, (_, _, d) in media.items()})
    for n, (_, t, _) in media.items():
        files['[Content_Types].xml'] = files['[Content_Types].xml'].replace('<Override', f'<Default Extension="{n.split(".")[-1]}" ContentType="{t}"/><Override', 1)
    return files


def backdrop(x, y):
    """Pale sky that turns into a pale meadow, with a sun at the top right"""
    if (x - 170) ** 2 + (y - 45) ** 2 < 26 ** 2:
        return 255, 236, 170
    hill = 205 + (x - 105) ** 2 // 400
    return (214, 236, 200) if y > hill else (205 + y // 8, 230 + y // 14, 250)


VML = ' xmlns:v="urn:schemas-microsoft-com:vml" xmlns:o="urn:schemas-microsoft-com:office:office"'
centred = '<w:jc w:val="center"/>'
body = (
    p('', 'BodyText', '<w:spacing w:before="1800"/>') + p('Summer garden party', 'Title', centred)
    + p('Saturday, 20 June 2026, from 15:00', 'Heading1', centred) + p('Garden of the Example family, 12 Placeholder Lane, Sampletown', 'BodyText', centred)
    + p('', 'BodyText') + p('We have lived here for ten years and would like to celebrate that with our neighbours and friends. There will be cake in the afternoon and a barbecue from 18:00.', 'BodyText', centred)
    + p('Please bring a salad or a dessert, and a chair if you have one that folds. Drinks are there. If it rains, we move into the garage.', 'BodyText', centred)
    + p('Let us know by 6 June how many of you are coming: garden@example.org', 'BodyText', centred) + p('Alice and Bob Example', 'Heading1', centred) + section())
files = document('Summer garden party', body, media={'backdrop.png': ('backdrop', 'image/png', png(210, 297, backdrop))}, extra_ns=VML)
background = '<w:background w:color="FFFFFF"><v:background id="page" o:bwmode="white" fillcolor="white"><v:fill r:id="backdrop" o:title="backdrop" recolor="t" type="frame"/></v:background></w:background>'
files['word/document.xml'] = files['word/document.xml'].replace('<w:body>', background + '<w:body>', 1)
files['word/settings.xml'] = files['word/settings.xml'].replace('<w:compat>', '<w:displayBackgroundShape/><w:compat>', 1)
save(target('docx'), files)
