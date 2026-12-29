#!/usr/bin/env python3
"""Report about water use (DOCX) with an equation that is too long for one line."""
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


def m(text):
    return f'<m:r><m:rPr><m:sty m:val="p"/></m:rPr><m:t>{escape(text)}</m:t></m:r>'


def equation(text):
    """Display equation, "centred as a group": the block is in the centre, its lines start at the same edge"""
    return p(f'<m:oMathPara><m:oMathParaPr><m:jc m:val="centerGroup"/></m:oMathParaPr><m:oMath>{m(text)}</m:oMath></m:oMathPara>')


READINGS = [1312, 1287, 1345, 1402, 1398, 1421, 1377, 1290, 1266, 1318, 1354, 1409, 1433, 1386, 1301, 1279, 1322, 1367, 1415, 1428, 1391, 1308, 1284, 1339, 1376, 1420, 1437, 1402]
body = (
    p('Water use of the swimming pool, February 2026', 'Title')
    + p('The meter is read every evening after closing time. This note shows how the monthly figure for the Sampletown pool was calculated.')
    + p('Total', 'Heading1') + p('The 28 daily readings, in cubic metres times ten, are added up:')
    + equation('Total=' + '+'.join(map(str, READINGS)) + f'={sum(READINGS)}')
    + p('Average', 'Heading1') + p('Divided by the number of days, the pool used this much water per day:')
    + equation(f'Average={sum(READINGS)}/28={sum(READINGS) / 28:.1f}')
    + p('Result', 'Heading1') + p('The use is highest on Fridays and Saturdays, when the filters are cleaned after closing time. Compared with February 2025, the pool used 3 percent less water.')
    + p('Alice Example checks the meter again in March, because the display was hard to read on two evenings.') + section())
save(target('docx'), document('Water use, February 2026', body, extra_ns=' xmlns:m="http://schemas.openxmlformats.org/officeDocument/2006/math"'))
