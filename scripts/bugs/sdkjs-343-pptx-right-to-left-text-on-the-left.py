#!/usr/bin/env python3
"""Opening hours of a library in Hebrew (PPTX): the paragraphs are right-to-left and set no alignment."""
from office import A, P, REL, XML, escape, ooxml, rels, save, target

NS = f'xmlns:a="{A}" xmlns:r="{REL}" xmlns:p="{P}"'
CM = 360000


def fill(color):
    return f'<a:solidFill><a:srgbClr val="{color}"/></a:solidFill>'


def para(text, size, color='2F3437', bold=0):
    # rtl="1" and no algn, so the text starts at the right edge
    return (f'<a:p><a:pPr marL="0" indent="0" rtl="1"><a:spcAft><a:spcPts val="1200"/></a:spcAft><a:buNone/></a:pPr>'
            f'<a:r><a:rPr lang="he-IL" sz="{size * 100}" b="{bold}">{fill(color)}<a:cs typeface="Liberation Sans"/></a:rPr><a:t>{escape(text)}</a:t></a:r></a:p>')


def sp(i, name, x, y, w, h, look='', text='<a:p><a:endParaRPr/></a:p>', ph=''):
    return (f'<p:sp><p:nvSpPr><p:cNvPr id="{i}" name="{name}"/><p:cNvSpPr/><p:nvPr>{ph}</p:nvPr></p:nvSpPr><p:spPr><a:xfrm><a:off x="{int(x * CM)}" y="{int(y * CM)}"/>'
            f'<a:ext cx="{int(w * CM)}" cy="{int(h * CM)}"/></a:xfrm><a:prstGeom prst="rect"><a:avLst/></a:prstGeom>{look}</p:spPr>'
            f'<p:txBody><a:bodyPr lIns="0" rIns="0"/><a:lstStyle/>{text}</p:txBody></p:sp>')


def tree(shapes, name='', bg=''):
    return (f'<p:cSld{name}>{bg}<p:spTree><p:nvGrpSpPr><p:cNvPr id="1" name=""/><p:cNvGrpSpPr/><p:nvPr/></p:nvGrpSpPr><p:grpSpPr/>{"".join(shapes)}</p:spTree></p:cSld>')


def slide(title, *lines):
    return [sp(12, 'Title', 2.5, 1.7, 28.8, 2, '', para(title, 36, '4B3B78', 1), '<p:ph type="title"/>'),
            sp(13, 'Text', 2.5, 5, 28.8, 11.5, '', ''.join(para(t, 24) for t in lines), '<p:ph type="body" idx="1"/>')]


slides = [
    # Opening hours: Sunday to Thursday, Friday, Saturday closed, story time on Tuesday
    slide('שעות הפתיחה של הספרייה', 'ימים ראשון עד חמישי: 9:00 עד 19:00', 'יום שישי: 9:00 עד 13:00', 'יום שבת: סגור', 'שעת סיפור לילדים: יום שלישי בשעה 16:30'),
    # Borrowing: free entry, five books for three weeks, return box at the entrance, questions
    slide('השאלת ספרים', 'הכניסה לספרייה חופשית', 'אפשר לשאול חמישה ספרים לשלושה שבועות', 'תיבת ההחזרה נמצאת ליד הכניסה', 'שאלות: library@example.org'),
]

color = lambda n, c: f'<a:{n}><a:srgbClr val="{c}"/></a:{n}>'
font = lambda n: f'<a:{n}><a:latin typeface="Liberation Sans"/><a:ea typeface=""/><a:cs typeface="Liberation Sans"/></a:{n}>'
solid = '<a:solidFill><a:schemeClr val="phClr"/></a:solidFill>'
theme = XML + (
    f'<a:theme xmlns:a="{A}" name="Library"><a:themeElements><a:clrScheme name="Library">'
    + ''.join(color(*c) for c in (('dk1', '000000'), ('lt1', 'FFFFFF'), ('dk2', '4B3B78'), ('lt2', 'F3F0F8'), ('accent1', '6A57A5'), ('accent2', '1F5F8B'), ('accent3', '6A8D3A'),
                                  ('accent4', 'C9A227'), ('accent5', '7D5A8C'), ('accent6', '3B8686'), ('hlink', '1F5F8B'), ('folHlink', '7D5A8C')))
    + f'</a:clrScheme><a:fontScheme name="Library">{font("majorFont")}{font("minorFont")}</a:fontScheme><a:fmtScheme name="Library"><a:fillStyleLst>{solid * 3}</a:fillStyleLst><a:lnStyleLst>'
    + ''.join(f'<a:ln w="{w}">{solid}</a:ln>' for w in (6350, 12700, 19050)) + f'</a:lnStyleLst><a:effectStyleLst>{"<a:effectStyle><a:effectLst/></a:effectStyle>" * 3}</a:effectStyleLst>'
    f'<a:bgFillStyleLst>{solid * 3}</a:bgFillStyleLst></a:fmtScheme></a:themeElements></a:theme>')
bg = f'<p:bg><p:bgPr>{fill("FFFFFF")}<a:effectLst/></p:bgPr></p:bg>'
master = XML + (f'<p:sldMaster {NS}>' + tree([sp(2, 'Bar', 0, 0, 33.867, 0.8, fill('6A57A5'))], bg=bg)
                + '<p:clrMap bg1="lt1" tx1="dk1" bg2="lt2" tx2="dk2" ' + ' '.join(f'accent{i}="accent{i}"' for i in range(1, 7)) + ' hlink="hlink" folHlink="folHlink"/>'
                '<p:sldLayoutIdLst><p:sldLayoutId id="2147483649" r:id="rId1"/></p:sldLayoutIdLst></p:sldMaster>')
clr = '<p:clrMapOvr><a:masterClrMapping/></p:clrMapOvr>'
layout = XML + f'<p:sldLayout {NS} type="tx">' + tree(slide('כותרת', 'טקסט'), ' name="Title and text"') + clr + '</p:sldLayout>'
n = range(1, len(slides) + 1)
files = {
    'ppt/presentation.xml': XML + f'<p:presentation {NS}><p:sldMasterIdLst><p:sldMasterId id="2147483648" r:id="rId100"/></p:sldMasterIdLst><p:sldIdLst>'
    + ''.join(f'<p:sldId id="{255 + i}" r:id="rId{i}"/>' for i in n) + f'</p:sldIdLst><p:sldSz cx="{int(33.867 * CM)}" cy="{int(19.05 * CM)}"/><p:notesSz cx="6858000" cy="9144000"/></p:presentation>',
    'ppt/_rels/presentation.xml.rels': rels(('rId100', 'slideMaster', 'slideMasters/slideMaster1.xml'), ('rId101', 'theme', 'theme/theme1.xml'), *((f'rId{i}', 'slide', f'slides/slide{i}.xml') for i in n)),
    'ppt/theme/theme1.xml': theme, 'ppt/slideMasters/slideMaster1.xml': master, 'ppt/slideLayouts/slideLayout1.xml': layout,
    'ppt/slideMasters/_rels/slideMaster1.xml.rels': rels(('rId1', 'slideLayout', '../slideLayouts/slideLayout1.xml'), ('rId2', 'theme', '../theme/theme1.xml')),
    'ppt/slideLayouts/_rels/slideLayout1.xml.rels': rels(('rId1', 'slideMaster', '../slideMasters/slideMaster1.xml')),
} | {f'ppt/slides/slide{i}.xml': XML + f'<p:sld {NS}>{tree(s)}{clr}</p:sld>' for i, s in enumerate(slides, 1)} | {
    f'ppt/slides/_rels/slide{i}.xml.rels': rels(('rId1', 'slideLayout', '../slideLayouts/slideLayout1.xml')) for i in n}
pml = 'officedocument.presentationml.'
types = {'ppt/presentation.xml': pml + 'presentation.main+xml', 'ppt/slideMasters/slideMaster1.xml': pml + 'slideMaster+xml', 'ppt/slideLayouts/slideLayout1.xml': pml + 'slideLayout+xml',
         'ppt/theme/theme1.xml': 'officedocument.theme+xml'} | {f'ppt/slides/slide{i}.xml': pml + 'slide+xml' for i in n}
save(target('pptx'), ooxml('ppt/presentation.xml', 'Library opening hours', types, files))
