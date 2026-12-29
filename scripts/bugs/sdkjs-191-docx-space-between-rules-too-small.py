#!/usr/bin/env python3
"""House rules of a youth hostel (DOCX). The file asks for the space after a paragraph and the space before the next one to be added up."""
from office import A, REL, W, XML, escape, ooxml, rels, save, target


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


def document(title, body, named='', parts={}, compat='<w:doNotUseHTMLParagraphAutoSpacing/>', fonts='w:ascii="Liberation Sans" w:hAnsi="Liberation Sans" w:cs="Liberation Sans"'):
    """parts: {name in word/: (type, inner XML)}, the relationship id is the name without .xml"""
    tight = '<w:spacing w:before="0" w:after="0"/>'
    ns = f'xmlns:w="{W}" xmlns:r="{REL}"'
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


RULES = (
    ('Arrival', 'Check-in is from 15:00 to 21:00. Please tell us if you arrive later, the front door is locked at 22:00.'),
    ('Rooms', 'Bed linen is on the bed. Please make your bed yourself and put the linen in the basket on the day you leave.'),
    ('Kitchen', 'The kitchen on the ground floor is open from 06:30 to 22:30. Wash up after cooking and write your name on food in the fridge.'),
    ('Quiet hours', 'It is quiet in the house from 22:00 to 07:00. The common room stays open until midnight.'),
    ('Bicycles', 'Bicycles stay in the shed behind the house. The key is at the front desk, a pump and tools are in the shed.'),
    ('Laundry', 'The washing machine takes tokens. A token costs 3 euros and is sold at the front desk.'),
    ('Departure', 'Please leave your room by 10:00. Luggage can stay in the locker room until the evening.'))
# Space between two rules: 12 pt after the text plus 12 pt before the next heading
named = style('Rule', 'Rule', '<w:keepNext/><w:spacing w:before="240" w:after="120"/>', '<w:b/><w:color w:val="2B4A5E"/><w:sz w:val="26"/>') + style('RuleText', 'Rule Text', '<w:spacing w:before="120" w:after="240"/>')
body = (p('House rules', 'Title') + p('Youth hostel Sampletown, 12 Station Road')
        + ''.join(p(head, 'Rule') + p(text, 'RuleText') for head, text in RULES)
        + p('Questions? Ask at the front desk or write to hostel@example.org.') + section())
save(target('docx'), document('House rules', body, named))
