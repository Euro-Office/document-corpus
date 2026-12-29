#!/usr/bin/env python3
"""Checklist for a move (DOCX) with a numbered list and a bullet list, to be saved as DOCX again."""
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


def level(n, kind, text, left, rpr=''):
    return (f'<w:lvl w:ilvl="{n}"><w:start w:val="1"/><w:numFmt w:val="{kind}"/><w:suff w:val="tab"/><w:lvlText w:val="{text}"/><w:lvlJc w:val="left"/>'
            f'<w:pPr><w:ind w:left="{left}" w:hanging="425"/></w:pPr><w:rPr>{rpr}</w:rPr></w:lvl>')


numbering = (
    f'<w:numbering xmlns:w="{W}">'
    '<w:abstractNum w:abstractNumId="0"><w:multiLevelType w:val="multilevel"/>' + level(0, 'decimal', '%1.', 425, '<w:b/>') + level(1, 'lowerLetter', '%2)', 850) + '</w:abstractNum>'
    '<w:abstractNum w:abstractNumId="1"><w:multiLevelType w:val="hybridMultilevel"/>' + level(0, 'bullet', '\u2022', 425) + level(1, 'bullet', '\u2013', 850) + '</w:abstractNum>'
    '<w:num w:numId="1"><w:abstractNumId w:val="0"/></w:num><w:num w:numId="2"><w:abstractNumId w:val="1"/></w:num></w:numbering>')


def item(text, lvl=0, num=1):
    return p(text, 'BodyText', f'<w:numPr><w:ilvl w:val="{lvl}"/><w:numId w:val="{num}"/></w:numPr><w:spacing w:after="40"/>')


body = (
    p('Office move, checklist', 'Title') + p('Example Design Studio moves from Sample Street to 7 Placeholder Lane on 27 March 2026. Tick off what is done and return the list to Alice Example.')
    + p('Before the move', 'Heading1')
    + item('Order boxes and labels') + item('Clear out the cupboards') + item('Old paper files go to the shredder', 1) + item('Files from the last ten years go into the archive', 1)
    + item('Tell customers and suppliers the new address') + item('Website and e-mail signature', 1) + item('Bank, insurance and tax office', 1) + item('Book the lift for the day of the move')
    + p('What everyone packs', 'Heading1')
    + item('The contents of your desk', 0, 2) + item('Your computer', 0, 2) + item('Screens stay on the desk, the movers wrap them', 1, 2) + item('Cables go into a bag with your name', 1, 2) + item('Plants, if they fit into your own car', 0, 2)
    + p('After the move', 'Heading1') + p('The new office opens on Monday, 30 March 2026, at 09:00. Breakfast is on the house.') + section())
save(target('docx'), document('Office move, checklist', body, parts={'numbering.xml': ('numbering', numbering)}))
