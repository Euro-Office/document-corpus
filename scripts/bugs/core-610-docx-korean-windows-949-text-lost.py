#!/usr/bin/env python3
"""Lunch menu in Korean (DOCX). The main document part is stored in the encoding windows-949 instead of UTF-8."""
from office import W, escape, ooxml, rels, save, target, XML


def p(text, style='', props='', run=''):
    ppr = (f'<w:pStyle w:val="{style}"/>' if style else '') + props
    return f'<w:p>{f"<w:pPr>{ppr}</w:pPr>" if ppr else ""}<w:r>{f"<w:rPr>{run}</w:rPr>" if run else ""}<w:t xml:space="preserve">{escape(text)}</w:t></w:r></w:p>'


# The first letter of the first dish exists in windows-949, but not in the older EUC-KR
MENU = [
    ('\ub620\uc58c\uafcd', '9,500'),  # Tom yum soup
    ('\ube44\ube54\ubc25', '8,000'),  # Bibimbap
    ('\uae40\uce58\ucc0c\uac1c', '7,500'),  # Kimchi stew
    ('\uc7a1\ucc44', '8,500'),  # Glass noodles with vegetables
    ('\ud574\ubb3c\ud30c\uc804', '11,000'),  # Seafood pancake
]
EDGE = ''.join(f'<w:{side} w:val="single" w:sz="4" w:space="0" w:color="9AA5A0"/>' for side in ('top', 'left', 'bottom', 'right', 'insideH', 'insideV'))


def row(cells, run=''):
    return '<w:tr>' + ''.join(f'<w:tc><w:tcPr><w:tcW w:w="{w}" w:type="dxa"/></w:tcPr>{p(t, props=a, run=run)}</w:tc>'
                              for t, w, a in zip(cells, (5600, 2400), ('', '<w:jc w:val="right"/>'))) + '</w:tr>'


body = (
    p('\uc624\ub298\uc758 \uc810\uc2ec \uba54\ub274', 'Title')  # Today's lunch menu
    + p('2026\ub144 1\uc6d4 15\uc77c \ubaa9\uc694\uc77c, 11:30 ~ 14:00')  # Thursday, 15 January 2026
    + f'<w:tbl><w:tblPr><w:tblW w:w="8000" w:type="dxa"/><w:tblBorders>{EDGE}</w:tblBorders><w:tblLayout w:type="fixed"/></w:tblPr><w:tblGrid><w:gridCol w:w="5600"/><w:gridCol w:w="2400"/></w:tblGrid>'
    + row(('\uba54\ub274', '\uac00\uaca9 (\uc6d0)'), '<w:b/>') + ''.join(row(m) for m in MENU) + '</w:tbl>'  # Dish, price (won)
    + p('\ubaa8\ub4e0 \uba54\ub274\uc5d0 \ubc25\uacfc \ubc18\ucc2c\uc774 \ud3ec\ud568\ub429\ub2c8\ub2e4.', props='<w:spacing w:before="240"/>')  # Rice and side dishes are included
    + p('\uc608\uc57d: lunch@example.org')  # Reservations
)
styles = XML + (f'<w:styles xmlns:w="{W}"><w:docDefaults><w:rPrDefault><w:rPr><w:rFonts w:ascii="NanumGothic" w:hAnsi="NanumGothic" w:eastAsia="NanumGothic" w:cs="NanumGothic"/><w:sz w:val="24"/><w:lang w:val="ko-KR"/></w:rPr></w:rPrDefault>'
                '<w:pPrDefault><w:pPr><w:spacing w:after="120" w:line="276" w:lineRule="auto"/></w:pPr></w:pPrDefault></w:docDefaults>'
                '<w:style w:type="paragraph" w:default="1" w:styleId="Normal"><w:name w:val="Normal"/></w:style>'
                '<w:style w:type="paragraph" w:styleId="Title"><w:name w:val="Title"/><w:basedOn w:val="Normal"/><w:pPr><w:spacing w:after="240"/></w:pPr><w:rPr><w:b/><w:color w:val="8C2F39"/><w:sz w:val="36"/></w:rPr></w:style>'
                '<w:style w:type="paragraph" w:styleId="Heading1"><w:name w:val="heading 1"/><w:basedOn w:val="Normal"/><w:pPr><w:keepNext/><w:spacing w:before="240"/><w:outlineLvl w:val="0"/></w:pPr><w:rPr><w:b/><w:color w:val="8C2F39"/><w:sz w:val="26"/></w:rPr></w:style></w:styles>')

document = f'<?xml version="1.0" encoding="windows-949" standalone="yes"?>\n<w:document xmlns:w="{W}"><w:body>{body}' + (
    '<w:sectPr><w:pgSz w:w="11906" w:h="16838"/><w:pgMar w:top="1134" w:right="1247" w:bottom="1134" w:left="1247" w:header="567" w:footer="567" w:gutter="0"/></w:sectPr></w:body></w:document>')
types = {f'word/{n}.xml': f'officedocument.wordprocessingml.{t}+xml' for n, t in (('document', 'document.main'), ('styles', 'styles'))}
save(target('docx'), ooxml('word/document.xml', 'Lunch menu', types, {
    'word/document.xml': document.encode('cp949'), 'word/styles.xml': styles, 'word/_rels/document.xml.rels': rels(('rId1', 'styles', 'styles.xml'))}))
