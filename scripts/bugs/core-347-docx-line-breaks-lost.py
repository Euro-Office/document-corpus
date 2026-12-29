#!/usr/bin/env python3
"""Notice of a repair shop (DOCX) with an address block and opening hours broken into lines with Shift+Enter."""
from office import W, XML, escape, ooxml, rels, save, target


def p(content, style='Normal', extra=''):
    """content: plain text or ready-made runs"""
    return f'<w:p><w:pPr><w:pStyle w:val="{style}"/>{extra}</w:pPr>' + (content if content.startswith('<') else f'<w:r><w:t>{escape(content)}</w:t></w:r>') + '</w:p>'


def lines(*texts):
    """One run with a manual line break (Shift+Enter) between the lines, the way Word writes it"""
    return '<w:r>' + '<w:br/>'.join(f'<w:t>{escape(t)}</w:t>' for t in texts) + '</w:r>'


body = (
    p(lines('Example Bicycle Repairs', '7 Placeholder Lane', 'Sampletown'), 'Address') + p('2 March 2026', 'Address')
    + p('We are moving', 'Title')
    + p('Dear customers,')
    + p('our workshop has become too small. From Monday, 16 March 2026 you will find us in the former bakery next to the station. The phone number stays the same.')
    + p('New address', 'Subhead') + p(lines('Example Bicycle Repairs', '31 Station Road, entrance in the yard', 'Sampletown', 'Phone 01632 960 456'))
    + p('Opening hours', 'Subhead') + p(lines('Monday to Wednesday: 9:00 to 17:00', 'Thursday: 9:00 to 19:00', 'Friday: 9:00 to 15:00', 'Saturday: by appointment'))
    + p('Good to know', 'Subhead')
    + p('The workshop is closed from 11 to 14 March. Bicycles that are ready can be collected until Tuesday, 10 March at 17:00. After that we take them with us to the new workshop.')
    + p(lines('See you at the new place!', 'Alice and Bob Example'), 'Normal', '<w:spacing w:before="360"/>') + '<w:sectPr><w:pgSz w:w="11906" w:h="16838"/><w:pgMar w:top="1418" w:right="1418" w:bottom="1134" w:left="1418" w:header="1418" w:footer="1134" w:gutter="0"/></w:sectPr>')


def style(sid, name, ppr='', rpr='', base='Normal'):
    return (f'<w:style w:type="paragraph" w:styleId="{sid}"><w:name w:val="{name}"/><w:basedOn w:val="{base}"/>'
            f'<w:pPr>{ppr}</w:pPr><w:rPr>{rpr}</w:rPr></w:style>')


styles = XML + (
    f'<w:styles xmlns:w="{W}"><w:docDefaults><w:rPrDefault><w:rPr><w:rFonts w:ascii="Liberation Sans" w:hAnsi="Liberation Sans" w:cs="Liberation Sans"/>'
    '<w:sz w:val="22"/><w:lang w:val="en-GB"/></w:rPr></w:rPrDefault></w:docDefaults>'
    '<w:style w:type="paragraph" w:default="1" w:styleId="Normal"><w:name w:val="Normal"/><w:pPr><w:spacing w:after="140" w:line="276" w:lineRule="auto"/></w:pPr></w:style>'
    + style('Title', 'Title', '<w:spacing w:after="80"/>', '<w:b/><w:color w:val="8A2B2B"/><w:sz w:val="40"/>')
    + style('Subhead', 'Subhead', '<w:keepNext/><w:spacing w:before="240" w:after="80"/>', '<w:b/><w:color w:val="8A2B2B"/><w:sz w:val="26"/>')
    + style('Address', 'Address', '<w:spacing w:after="360"/>')
    + '</w:styles>')

wml = 'officedocument.wordprocessingml.'
# Spaces between paragraphs add up, before and after the fix of core#348
settings = XML + f'<w:settings xmlns:w="{W}"><w:compat><w:doNotUseHTMLParagraphAutoSpacing/></w:compat></w:settings>'
parts = {'styles': styles, 'settings': settings}
save(target('docx'), ooxml('word/document.xml', 'New address of the bicycle repair shop', {'word/document.xml': wml + 'document.main+xml'}
                           | {f'word/{n}.xml': f'{wml}{n.rstrip("0123456789")}+xml' for n in parts}, {
    'word/document.xml': XML + f'<w:document xmlns:w="{W}"><w:body>{body}</w:body></w:document>',
    'word/_rels/document.xml.rels': rels(*((n, n.rstrip('0123456789'), f'{n}.xml') for n in parts))} | {f'word/{n}.xml': x for n, x in parts.items()}))
