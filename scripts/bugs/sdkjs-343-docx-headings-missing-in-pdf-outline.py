#!/usr/bin/env python3
"""Handbook for volunteers (DOCX) with headings on three levels."""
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


body = (
    p('Handbook for volunteers', 'Title') + p('Animal shelter Sampletown, edition of January 2026')
    + p('Your first day', 'Heading1') + p('Come to the office at 09:00. Carol Example shows you the house and gives you a key card and work clothes.')
    + p('What to bring', 'Heading2') + p('Sturdy shoes, a rain jacket and something to eat. Drinks are in the kitchen.')
    + p('Who to ask', 'Heading2') + p('The names of the people on duty are on the board next to the office.')
    + p('Working with animals', 'Heading1') + p('Never enter a kennel alone in the first four weeks.')
    + p('Dogs', 'Heading2') + p('Dogs go out three times a day, always on a lead.')
    + p('Walks', 'Heading3') + p('A walk takes at least 30 minutes. Write the time in the list at the gate.')
    + p('Feeding', 'Heading3') + p('Dogs are fed at 08:00 and 17:00. The amount is on the card at the kennel.')
    + p('Cats', 'Heading2') + p('The cat rooms are cleaned every morning. Close the first door before you open the second one.')
    + p('Safety', 'Heading1', '<w:pageBreakBefore/>') + p('Report every bite and every scratch at the office, even small ones.')
    + p('First aid', 'Heading2') + p('First-aid boxes hang in the office, in the kitchen and at the gate.')
    + p('Fire', 'Heading2') + p('Leave the house by the nearest exit and go to the meeting point in the car park. Do not go back for the animals, the fire brigade does that.')
    + p('Contact', 'Heading1') + p('Office: 09:00 to 18:00, volunteers@example.org') + section())
named = ''.join(style(f'Heading{n}', f'heading {n}', f'<w:keepNext/><w:spacing w:before="200" w:after="80"/><w:outlineLvl w:val="{n - 1}"/>', f'<w:b/><w:color w:val="2B4A5E"/><w:sz w:val="{size}"/>') for n, size in ((2, 24), (3, 22)))
save(target('docx'), document('Handbook for volunteers', body, named, compat=''))
