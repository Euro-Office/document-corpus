#!/usr/bin/env python3
"""Instructions for a computer course (DOCX). The text uses the font Times, the commands use Courier."""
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


def mono(text):
    return p(r(text, '<w:rFonts w:ascii="Courier" w:hAnsi="Courier" w:cs="Courier"/><w:sz w:val="20"/>'), 'BodyText', '<w:spacing w:after="0"/><w:ind w:left="567"/>')


gap = '<w:spacing w:before="140"/>'
body = (
    p('Course sheet 3: files and folders', 'Title')
    + p('This sheet belongs to the evening course at the Sampletown adult education centre. Work in pairs and write down what you see.')
    + p('Look around', 'Heading1') + p('Open the terminal and list what is in your home folder. The first column shows the rights, the last column the name.')
    + mono('$ ls -l') + mono('drwxr-xr-x  2 alice  course  4096 Jan 15 19:02 letters') + mono('drwxr-xr-x  2 alice  course  4096 Jan 15 19:04 photos') + mono('-rw-r--r--  1 alice  course   812 Jan 15 19:10 notes.txt')
    + p('In a font with fixed width the columns stand exactly below each other. That is why commands are printed in Courier.', 'BodyText', gap)
    + p('Create a folder', 'Heading1') + p('Create a folder for the course and copy your notes into it. The computer does not answer if everything went well.')
    + mono('$ mkdir course') + mono('$ cp notes.txt course/') + mono('$ ls course') + mono('notes.txt')
    + p('Questions', 'Heading1', gap) + p('Which of the entries in the first list are folders? How can you see it? What happens if you create the folder a second time?')
    + p('Bring your answers to the next evening on 22 January 2026.') + section())
save(target('docx'), document('Course sheet 3', body, fonts='w:ascii="Times" w:hAnsi="Times" w:cs="Times"'))
