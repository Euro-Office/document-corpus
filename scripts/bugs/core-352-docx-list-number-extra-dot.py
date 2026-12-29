#!/usr/bin/env python3
"""House rules (DOCX) numbered 1., 1.1, 1.2 and so on, the second level without a dot at the end."""
from office import W, XML, escape, ooxml, rels, save, target


def p(content, style='Normal', extra=''):
    """content: plain text or ready-made runs"""
    return f'<w:p><w:pPr><w:pStyle w:val="{style}"/>{extra}</w:pPr>' + (content if content.startswith('<') else f'<w:r><w:t>{escape(content)}</w:t></w:r>') + '</w:p>'


RULES = {
    'Access': ('The hall is open to visitors from the age of 14. Younger children need an adult with them.', 'Every visitor registers at the desk before the first climb.',
               'Day tickets are valid until closing time and cannot be passed on.'),
    'Equipment': ('Rented harnesses and shoes are returned to the desk, not left in the lockers.', 'Own ropes must be marked with the year of purchase. For details see rule 3.2.',
                  'Damaged equipment is reported at once, even if it still seems to work.'),
    'Safety': ('Partners check each other\'s knot and harness before every climb.', 'Ropes older than ten years may not be used.',
               'Nobody stands or sits below a climber.', 'Holds that turn are reported to the staff. Do not tighten them yourself.'),
    'Lost property': ('Found items are kept at the desk for four weeks.', 'Valuables are handed to the lost property office in Sampletown.')}


def numbered(text, level, style):
    return p(text, style, f'<w:numPr><w:ilvl w:val="{level}"/><w:numId w:val="1"/></w:numPr>')


body = (p('House rules of the climbing hall', 'Title') + p('Valid from 1 February 2026. Please quote the number of a rule when you write to us, for example "rule 2.3".')
        + ''.join(numbered(head, 0, 'Chapter') + ''.join(numbered(t, 1, 'Rule') for t in rules) for head, rules in RULES.items())
        + p('Questions about the rules go to climbing@example.org.', 'Normal', '<w:spacing w:before="280"/>') + '<w:sectPr><w:pgSz w:w="11906" w:h="16838"/><w:pgMar w:top="1418" w:right="1418" w:bottom="1134" w:left="1418" w:header="1418" w:footer="1134" w:gutter="0"/></w:sectPr>')
numbering = XML + (
    f'<w:numbering xmlns:w="{W}"><w:abstractNum w:abstractNumId="0"><w:multiLevelType w:val="multilevel"/>'
    # No character after the last placeholder: rule 1.1, not 1.1.
    + ''.join(f'<w:lvl w:ilvl="{i}"><w:start w:val="1"/><w:numFmt w:val="decimal"/><w:lvlText w:val="{text}"/><w:lvlJc w:val="left"/>'
              '<w:pPr><w:tabs><w:tab w:val="num" w:pos="709"/></w:tabs><w:ind w:left="709" w:hanging="709"/></w:pPr></w:lvl>' for i, text in enumerate(('%1.', '%1.%2')))
    + '</w:abstractNum><w:num w:numId="1"><w:abstractNumId w:val="0"/></w:num></w:numbering>')


def style(sid, name, ppr='', rpr='', base='Normal'):
    return (f'<w:style w:type="paragraph" w:styleId="{sid}"><w:name w:val="{name}"/><w:basedOn w:val="{base}"/>'
            f'<w:pPr>{ppr}</w:pPr><w:rPr>{rpr}</w:rPr></w:style>')


styles = XML + (
    f'<w:styles xmlns:w="{W}"><w:docDefaults><w:rPrDefault><w:rPr><w:rFonts w:ascii="Liberation Sans" w:hAnsi="Liberation Sans" w:cs="Liberation Sans"/>'
    '<w:sz w:val="22"/><w:lang w:val="en-GB"/></w:rPr></w:rPrDefault></w:docDefaults>'
    '<w:style w:type="paragraph" w:default="1" w:styleId="Normal"><w:name w:val="Normal"/><w:pPr><w:spacing w:after="140" w:line="276" w:lineRule="auto"/></w:pPr></w:style>'
    + style('Title', 'Title', '<w:spacing w:after="80"/>', '<w:b/><w:color w:val="1E6B52"/><w:sz w:val="40"/>')
    + style('Chapter', 'Chapter', '<w:keepNext/><w:spacing w:before="280" w:after="80"/>', '<w:b/><w:color w:val="1E6B52"/><w:sz w:val="26"/>') + style('Rule', 'Rule', '<w:spacing w:after="80"/>')
    + '</w:styles>')

wml = 'officedocument.wordprocessingml.'
# Spaces between paragraphs add up, before and after the fix of core#348
settings = XML + f'<w:settings xmlns:w="{W}"><w:compat><w:doNotUseHTMLParagraphAutoSpacing/></w:compat></w:settings>'
parts = {'styles': styles, 'numbering': numbering, 'settings': settings}
save(target('docx'), ooxml('word/document.xml', 'House rules of the Sampletown climbing hall', {'word/document.xml': wml + 'document.main+xml'}
                           | {f'word/{n}.xml': f'{wml}{n.rstrip("0123456789")}+xml' for n in parts}, {
    'word/document.xml': XML + f'<w:document xmlns:w="{W}"><w:body>{body}</w:body></w:document>',
    'word/_rels/document.xml.rels': rels(*((n, n.rstrip('0123456789'), f'{n}.xml') for n in parts))} | {f'word/{n}.xml': x for n, x in parts.items()}))
