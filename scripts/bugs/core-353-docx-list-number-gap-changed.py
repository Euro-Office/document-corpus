#!/usr/bin/env python3
"""Quiz sheet (DOCX) whose question and answer numbers are followed by a space or by nothing, not by a tab."""
from office import W, XML, escape, ooxml, rels, save, target


def p(content, style='Normal', extra=''):
    """content: plain text or ready-made runs"""
    return f'<w:p><w:pPr><w:pStyle w:val="{style}"/>{extra}</w:pPr>' + (content if content.startswith('<') else f'<w:r><w:t>{escape(content)}</w:t></w:r>') + '</w:p>'


QUIZ = [('Which planet is closest to the sun?', ('Venus', 'Mercury', 'Mars')), ('How many minutes does a football match last without extra time?', ('80', '90', '100')),
        ('Which of these animals is a mammal?', ('Dolphin', 'Penguin', 'Trout')), ('What do you get when you mix blue and yellow paint?', ('Green', 'Purple', 'Orange')),
        ('How many strings does a violin have, if none of them is broken and nobody has added a fifth one for a special tuning?', ('Four', 'Six', 'Seven'))]
TASKS = ('Write clearly, the jury has to read your answers.', 'Put your phones away before the first question.', 'Hand in the sheet when the bell rings.')


def numbered(text, level, num, style):
    return p(text, style, f'<w:numPr><w:ilvl w:val="{level}"/><w:numId w:val="{num}"/></w:numPr>')


body = p('Neighbourhood quiz', 'Title') + p('Sampletown community room, Friday 13 March 2026, 19:00. Team: _______________') + p('Before you start', 'Subhead')
body += ''.join(numbered(t, 0, 2, 'Normal') for t in TASKS) + p('Questions', 'Subhead')
for question, answers in QUIZ:
    body += numbered(question, 0, 1, 'Question') + ''.join(numbered(a, 1, 1, 'Answer') for a in answers)
body += p('Each correct answer gives one point. In case of a tie, the team that handed in first wins. Prizes are donated by the Example Bakery.', 'Normal', '<w:spacing w:before="280"/>') + '<w:sectPr><w:pgSz w:w="11906" w:h="16838"/><w:pgMar w:top="1418" w:right="1418" w:bottom="1134" w:left="1418" w:header="1418" w:footer="1134" w:gutter="0"/></w:sectPr>'


def level(n, fmt, text, follow, left, rpr=''):
    """follow is what Word calls "Follow number with": space, nothing or (default) tab"""
    return (f'<w:lvl w:ilvl="{n}"><w:start w:val="1"/><w:numFmt w:val="{fmt}"/><w:suff w:val="{follow}"/><w:lvlText w:val="{text}"/><w:lvlJc w:val="left"/>'
            f'<w:pPr><w:ind w:left="{left}" w:firstLine="0"/></w:pPr><w:rPr>{rpr}</w:rPr></w:lvl>')


numbering = XML + (
    f'<w:numbering xmlns:w="{W}"><w:abstractNum w:abstractNumId="0"><w:multiLevelType w:val="multilevel"/>'
    + level(0, 'decimal', 'Question %1:', 'space', 0, '<w:b/>') + level(1, 'lowerLetter', '[%2]', 'space', 567)
    + '</w:abstractNum><w:abstractNum w:abstractNumId="1"><w:multiLevelType w:val="singleLevel"/>' + level(0, 'bullet', '\u2192', 'nothing', 0) + '</w:abstractNum>'
    + ''.join(f'<w:num w:numId="{n + 1}"><w:abstractNumId w:val="{n}"/></w:num>' for n in (0, 1)) + '</w:numbering>')


def style(sid, name, ppr='', rpr='', base='Normal'):
    return (f'<w:style w:type="paragraph" w:styleId="{sid}"><w:name w:val="{name}"/><w:basedOn w:val="{base}"/>'
            f'<w:pPr>{ppr}</w:pPr><w:rPr>{rpr}</w:rPr></w:style>')


styles = XML + (
    f'<w:styles xmlns:w="{W}"><w:docDefaults><w:rPrDefault><w:rPr><w:rFonts w:ascii="Liberation Sans" w:hAnsi="Liberation Sans" w:cs="Liberation Sans"/>'
    '<w:sz w:val="22"/><w:lang w:val="en-GB"/></w:rPr></w:rPrDefault></w:docDefaults>'
    '<w:style w:type="paragraph" w:default="1" w:styleId="Normal"><w:name w:val="Normal"/><w:pPr><w:spacing w:after="140" w:line="276" w:lineRule="auto"/></w:pPr></w:style>'
    + style('Title', 'Title', '<w:spacing w:after="80"/>', '<w:b/><w:color w:val="7A3E12"/><w:sz w:val="40"/>')
    + style('Subhead', 'Subhead', '<w:keepNext/><w:spacing w:before="240" w:after="80"/>', '<w:b/><w:color w:val="7A3E12"/><w:sz w:val="26"/>')
    + style('Question', 'Question', '<w:keepNext/><w:spacing w:before="200" w:after="60"/>') + style('Answer', 'Answer', '<w:spacing w:after="40"/>')
    + '</w:styles>')

wml = 'officedocument.wordprocessingml.'
# Spaces between paragraphs add up, before and after the fix of core#348
settings = XML + f'<w:settings xmlns:w="{W}"><w:compat><w:doNotUseHTMLParagraphAutoSpacing/></w:compat></w:settings>'
parts = {'styles': styles, 'numbering': numbering, 'settings': settings}
save(target('docx'), ooxml('word/document.xml', 'Neighbourhood quiz', {'word/document.xml': wml + 'document.main+xml'}
                           | {f'word/{n}.xml': f'{wml}{n.rstrip("0123456789")}+xml' for n in parts}, {
    'word/document.xml': XML + f'<w:document xmlns:w="{W}"><w:body>{body}</w:body></w:document>',
    'word/_rels/document.xml.rels': rels(*((n, n.rstrip('0123456789'), f'{n}.xml') for n in parts))} | {f'word/{n}.xml': x for n, x in parts.items()}))
