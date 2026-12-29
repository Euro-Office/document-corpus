#!/usr/bin/env python3
"""Induction deck for museum volunteers (PPTX) whose agenda entries link to the other slides."""
from office import A, P, REL, XML, escape, ooxml, rels, save, target

NS = f'xmlns:a="{A}" xmlns:r="{REL}" xmlns:p="{P}"'
CM = 360000
SLIDES = [
    ('Before you start', ['Pick up your badge and locker key at the side entrance', 'Sign the attendance sheet, also when you leave', 'Your contact for the day is written on the board in the staff room']),
    ('Your first shift', ['You accompany an experienced volunteer for two hours', 'Morning shift 09:30 to 13:00, afternoon shift 12:45 to 17:15', 'Breaks: 20 minutes, please tell the front desk']),
    ('Guiding visitors', ['Greet visitors and offer the free floor plan', 'Photos without flash are allowed, except in room 7', 'Questions you cannot answer go to guides@example.org']),
    ('In an emergency', ['Call the control room on extension 112', 'Lead visitors to the assembly point in the courtyard', 'Do not use the lifts, do not go back for belongings']),
]


def shape(i, name, x, y, w, h, paras, ph=''):
    body = '<a:bodyPr wrap="square" lIns="0" rIns="0"><a:normAutofit/></a:bodyPr><a:lstStyle/>' + ''.join(paras)
    return (f'<p:sp><p:nvSpPr><p:cNvPr id="{i}" name="{name}"/><p:cNvSpPr/><p:nvPr>{ph}</p:nvPr></p:nvSpPr><p:spPr><a:xfrm><a:off x="{int(x * CM)}" y="{int(y * CM)}"/>'
            f'<a:ext cx="{int(w * CM)}" cy="{int(h * CM)}"/></a:xfrm><a:prstGeom prst="rect"><a:avLst/></a:prstGeom></p:spPr><p:txBody>{body}</p:txBody></p:sp>')


def para(text, size, color='2F3437', bold=0, link='', space=900):
    jump = f'<a:hlinkClick r:id="{link}" action="ppaction://hlinksldjump"/>' if link else ''
    return (f'<a:p><a:pPr marL="0" indent="0"><a:spcAft><a:spcPts val="{space}"/></a:spcAft><a:buNone/></a:pPr><a:r><a:rPr lang="en-GB" sz="{size * 100}" b="{bold}">'
            f'<a:solidFill><a:srgbClr val="{color}"/></a:solidFill>{jump}</a:rPr><a:t>{escape(text)}</a:t></a:r></a:p>')


def tree(shapes, bg=''):
    return f'<p:cSld>{bg}<p:spTree><p:nvGrpSpPr><p:cNvPr id="1" name=""/><p:cNvGrpSpPr/><p:nvPr/></p:nvGrpSpPr><p:grpSpPr/>{"".join(shapes)}</p:spTree></p:cSld>'


def slide(title, paras):
    return XML + f'<p:sld {NS}>' + tree([
        shape(2, 'Title', 2.5, 1.6, 28.8, 2.4, [para(title, 34, '7A3E1D', 1)], '<p:ph type="title"/>'),
        shape(3, 'Text', 2.5, 5, 28.8, 11.5, paras)]) + '<p:clrMapOvr><a:masterClrMapping/></p:clrMapOvr></p:sld>'


slides = [
    slide('Welcome to the volunteer team', [para('Sampletown Museum, induction for new volunteers', 22), para('Spring season 2026', 18, '6B7075')]),
    # Each agenda entry jumps to its slide: Before you start = slide 3 ... In an emergency = slide 6
    slide('Agenda', [para('Click on a topic to go to its slide', 16, '6B7075', space=1800)] + [para(t, 24, '1F5F8B', 0, f'rId{n}', 1400) for n, (t, _) in enumerate(SLIDES, 2)]),
] + [slide(t, [para('\u2022  ' + s, 22, space=1400) for s in lines]) for t, lines in SLIDES]

theme = XML + (
    f'<a:theme xmlns:a="{A}" name="Museum"><a:themeElements><a:clrScheme name="Museum"><a:dk1><a:srgbClr val="000000"/></a:dk1><a:lt1><a:srgbClr val="FFFFFF"/></a:lt1>'
    + ''.join(f'<a:{n}><a:srgbClr val="{c}"/></a:{n}>' for n, c in (('dk2', '7A3E1D'), ('lt2', 'FBF6EF'), ('accent1', 'B5651D'), ('accent2', '1F5F8B'), ('accent3', '6A8D3A'),
                                                                 ('accent4', 'C9A227'), ('accent5', '7D5A8C'), ('accent6', '3B8686'), ('hlink', '1F5F8B'), ('folHlink', '1F5F8B')))
    + '</a:clrScheme><a:fontScheme name="Museum">' + ''.join(f'<a:{k}><a:latin typeface="Liberation Sans"/><a:ea typeface=""/><a:cs typeface=""/></a:{k}>' for k in ('majorFont', 'minorFont'))
    + '</a:fontScheme><a:fmtScheme name="Museum"><a:fillStyleLst>' + '<a:solidFill><a:schemeClr val="phClr"/></a:solidFill>' * 3 + '</a:fillStyleLst><a:lnStyleLst>'
    + ''.join(f'<a:ln w="{w}"><a:solidFill><a:schemeClr val="phClr"/></a:solidFill></a:ln>' for w in (6350, 12700, 19050)) + '</a:lnStyleLst><a:effectStyleLst>'
    + '<a:effectStyle><a:effectLst/></a:effectStyle>' * 3 + '</a:effectStyleLst><a:bgFillStyleLst>' + '<a:solidFill><a:schemeClr val="phClr"/></a:solidFill>' * 3
    + '</a:bgFillStyleLst></a:fmtScheme></a:themeElements></a:theme>')
bg = '<p:bg><p:bgPr><a:solidFill><a:srgbClr val="FBF6EF"/></a:solidFill><a:effectLst/></p:bgPr></p:bg>'
master = XML + (f'<p:sldMaster {NS}>' + tree([shape(2, 'Title', 2.5, 1.6, 28.8, 2.4, [para('Title', 34)], '<p:ph type="title"/>')], bg)
                + '<p:clrMap bg1="lt1" tx1="dk1" bg2="lt2" tx2="dk2" accent1="accent1" accent2="accent2" accent3="accent3" accent4="accent4" accent5="accent5" accent6="accent6" hlink="hlink" folHlink="folHlink"/>'
                '<p:sldLayoutIdLst><p:sldLayoutId id="2147483649" r:id="rId1"/></p:sldLayoutIdLst></p:sldMaster>')
layout = XML + f'<p:sldLayout {NS} type="titleOnly">' + tree([shape(2, 'Title', 2.5, 1.6, 28.8, 2.4, [para('Title', 34)], '<p:ph type="title"/>')]).replace('<p:cSld>', '<p:cSld name="Title only">') + '<p:clrMapOvr><a:masterClrMapping/></p:clrMapOvr></p:sldLayout>'
n = len(slides)
files = {
    'ppt/presentation.xml': XML + f'<p:presentation {NS}><p:sldMasterIdLst><p:sldMasterId id="2147483648" r:id="rId100"/></p:sldMasterIdLst><p:sldIdLst>'
    + ''.join(f'<p:sldId id="{255 + i}" r:id="rId{i}"/>' for i in range(1, n + 1)) + f'</p:sldIdLst><p:sldSz cx="{int(33.867 * CM)}" cy="{int(19.05 * CM)}"/><p:notesSz cx="6858000" cy="9144000"/></p:presentation>',
    'ppt/_rels/presentation.xml.rels': rels(('rId100', 'slideMaster', 'slideMasters/slideMaster1.xml'), ('rId101', 'theme', 'theme/theme1.xml'), *((f'rId{i}', 'slide', f'slides/slide{i}.xml') for i in range(1, n + 1))),
    'ppt/theme/theme1.xml': theme, 'ppt/slideMasters/slideMaster1.xml': master, 'ppt/slideLayouts/slideLayout1.xml': layout,
    'ppt/slideMasters/_rels/slideMaster1.xml.rels': rels(('rId1', 'slideLayout', '../slideLayouts/slideLayout1.xml'), ('rId2', 'theme', '../theme/theme1.xml')),
    'ppt/slideLayouts/_rels/slideLayout1.xml.rels': rels(('rId1', 'slideMaster', '../slideMasters/slideMaster1.xml')),
}
for i, s in enumerate(slides, 1):
    files[f'ppt/slides/slide{i}.xml'] = s
    links = [(f'rId{k}', 'slide', f'slide{k + 1}.xml') for k in range(2, 2 + len(SLIDES))] if i == 2 else []
    files[f'ppt/slides/_rels/slide{i}.xml.rels'] = rels(('rId1', 'slideLayout', '../slideLayouts/slideLayout1.xml'), *links)
pml = 'officedocument.presentationml.'
types = {'ppt/presentation.xml': pml + 'presentation.main+xml', 'ppt/slideMasters/slideMaster1.xml': pml + 'slideMaster+xml', 'ppt/slideLayouts/slideLayout1.xml': pml + 'slideLayout+xml',
         'ppt/theme/theme1.xml': 'officedocument.theme+xml'} | {f'ppt/slides/slide{i}.xml': pml + 'slide+xml' for i in range(1, n + 1)}
save(target('pptx'), ooxml('ppt/presentation.xml', 'Induction for new volunteers', types, files))
