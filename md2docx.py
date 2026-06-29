#!/usr/bin/env python3
"""Minimal, dependency-free Markdown -> .docx converter tailored for the thesis.

Supported source syntax (one block per paragraph, blocks separated by blank lines):
  TITLEPAGE ... ENDTITLE   -> centered title-page lines (use | to separate lines; *line* = smaller)
  # Heading 1   -> Heading1 (page break before, centered, bold 14pt)
  ## Heading 2  -> Heading2 (bold 13pt)
  ### Heading 3 -> Heading3 (bold italic 12pt)
  >>PAGEBREAK   -> explicit page break
  >>TOC         -> placeholder paragraph (kept simple)
  | a | b |     -> markdown table (consecutive lines; a line of |---|---| is the separator)
  CENTER: text  -> centered single paragraph (used for table captions / sources)
  plain text    -> Normal justified paragraph
Inline: **bold**, *italic*.
"""
import re, zipfile, html, sys

def esc(t):
    return html.escape(t, quote=False)

def inline_runs(text, base_rpr=""):
    """Convert inline **bold**/*italic* to a list of (text, rpr) runs."""
    # tokenize
    tokens = re.split(r'(\*\*.*?\*\*|\*.*?\*)', text)
    runs = []
    for tok in tokens:
        if not tok:
            continue
        if tok.startswith('**') and tok.endswith('**') and len(tok) >= 4:
            runs.append((tok[2:-2], base_rpr + '<w:b/>'))
        elif tok.startswith('*') and tok.endswith('*') and len(tok) >= 2:
            runs.append((tok[1:-1], base_rpr + '<w:i/>'))
        else:
            runs.append((tok, base_rpr))
    return runs

def run_xml(text, rpr=""):
    # preserve spaces
    return ('<w:r>' + (f'<w:rPr>{rpr}</w:rPr>' if rpr else '') +
            f'<w:t xml:space="preserve">{esc(text)}</w:t></w:r>')

def para(text, style=None, jc=None, base_rpr="", spacing_after=None):
    ppr = ''
    inner = ''
    if style:
        inner += f'<w:pStyle w:val="{style}"/>'
    if jc:
        inner += f'<w:jc w:val="{jc}"/>'
    if spacing_after is not None:
        inner += f'<w:spacing w:after="{spacing_after}"/>'
    if inner:
        ppr = f'<w:pPr>{inner}</w:pPr>'
    runs = ''.join(run_xml(t, r) for t, r in inline_runs(text, base_rpr))
    return f'<w:p>{ppr}{runs}</w:p>'

def pagebreak():
    return '<w:p><w:r><w:br w:type="page"/></w:r></w:p>'

def table_xml(rows):
    # rows: list of list of cell strings; first row treated as header (bold)
    ncols = max(len(r) for r in rows)
    # table grid
    grid = ''.join('<w:gridCol w:w="%d"/>' % int(9360/ncols) for _ in range(ncols))
    trs = ''
    for ri, row in enumerate(rows):
        tcs = ''
        cells = row + [''] * (ncols - len(row))
        for cell in cells:
            base = '<w:b/>' if ri == 0 else ''
            runs = ''.join(run_xml(t, r) for t, r in inline_runs(cell, base))
            if not runs:
                runs = '<w:r><w:t xml:space="preserve"></w:t></w:r>'
            shd = '<w:shd w:val="clear" w:color="auto" w:fill="D9E2F3"/>' if ri == 0 else ''
            tcs += ('<w:tc><w:tcPr>'
                    f'<w:tcW w:w="{int(9360/ncols)}" w:type="dxa"/>{shd}'
                    '<w:tcMar><w:top w:w="40" w:type="dxa"/><w:bottom w:w="40" w:type="dxa"/>'
                    '<w:left w:w="80" w:type="dxa"/><w:right w:w="80" w:type="dxa"/></w:tcMar>'
                    '<w:vAlign w:val="center"/></w:tcPr>'
                    f'<w:p><w:pPr><w:spacing w:after="0" w:line="240" w:lineRule="auto"/>'
                    f'<w:jc w:val="left"/></w:pPr>{runs}</w:p></w:tc>')
        trs += f'<w:tr>{tcs}</w:tr>'
    borders = ('<w:tblBorders>'
               '<w:top w:val="single" w:sz="4" w:space="0" w:color="000000"/>'
               '<w:left w:val="single" w:sz="4" w:space="0" w:color="000000"/>'
               '<w:bottom w:val="single" w:sz="4" w:space="0" w:color="000000"/>'
               '<w:right w:val="single" w:sz="4" w:space="0" w:color="000000"/>'
               '<w:insideH w:val="single" w:sz="4" w:space="0" w:color="000000"/>'
               '<w:insideV w:val="single" w:sz="4" w:space="0" w:color="000000"/>'
               '</w:tblBorders>')
    tblpr = (f'<w:tblPr><w:tblW w:w="9360" w:type="dxa"/>{borders}'
             '<w:tblLook w:val="04A0"/></w:tblPr>')
    return f'<w:tbl>{tblpr}<w:tblGrid>{grid}</w:tblGrid>{trs}</w:tbl>'

def parse(md):
    lines = md.split('\n')
    blocks = []
    i = 0
    n = len(lines)
    buf = []
    def flush():
        nonlocal buf
        if buf:
            text = ' '.join(l.strip() for l in buf).strip()
            if text:
                blocks.append(('p', text))
            buf = []
    while i < n:
        line = lines[i]
        s = line.strip()
        if s == '':
            flush(); i += 1; continue
        if s == '>>PAGEBREAK':
            flush(); blocks.append(('pb', None)); i += 1; continue
        if s.startswith('TITLEPAGE'):
            flush()
            j = i + 1; tl = []
            while j < n and lines[j].strip() != 'ENDTITLE':
                tl.append(lines[j]); j += 1
            blocks.append(('title', tl)); i = j + 1; continue
        if s.startswith('CENTER:'):
            flush(); blocks.append(('center', s[len('CENTER:'):].strip())); i += 1; continue
        if s.startswith('### '):
            flush(); blocks.append(('h3', s[4:].strip())); i += 1; continue
        if s.startswith('## '):
            flush(); blocks.append(('h2', s[3:].strip())); i += 1; continue
        if s.startswith('# '):
            flush(); blocks.append(('h1', s[2:].strip())); i += 1; continue
        if s.startswith('|'):
            flush()
            tbl = []
            while i < n and lines[i].strip().startswith('|'):
                row = lines[i].strip()
                cells = [c.strip() for c in row.strip('|').split('|')]
                # skip separator rows like |---|---|
                if all(re.fullmatch(r':?-{2,}:?', c.replace(' ', '')) for c in cells if c != ''):
                    i += 1; continue
                tbl.append(cells); i += 1
            blocks.append(('table', tbl)); continue
        buf.append(line); i += 1
    flush()
    return blocks

def build(md, out_path):
    blocks = parse(md)
    body = []
    for kind, val in blocks:
        if kind == 'p':
            body.append(para(val, style='BodyText'))
        elif kind == 'center':
            body.append(para(val, style='Caption', jc='center'))
        elif kind == 'h1':
            body.append(para(val, style='Heading1', jc='center'))
        elif kind == 'h2':
            body.append(para(val, style='Heading2'))
        elif kind == 'h3':
            body.append(para(val, style='Heading3'))
        elif kind == 'pb':
            body.append(pagebreak())
        elif kind == 'title':
            # spacer
            body.append('<w:p><w:pPr><w:spacing w:before="2400"/></w:pPr></w:p>')
            for tl in val:
                t = tl.strip()
                if not t:
                    body.append('<w:p/>'); continue
                small = t.startswith('*') and t.endswith('*')
                txt = t.strip('*')
                sz = '24' if small else '36'
                rpr = f'<w:rFonts w:ascii="Times New Roman" w:hAnsi="Times New Roman"/><w:b/><w:sz w:val="{sz}"/>'
                body.append(f'<w:p><w:pPr><w:jc w:val="center"/><w:spacing w:after="240"/></w:pPr>'
                            f'<w:r><w:rPr>{rpr}</w:rPr><w:t xml:space="preserve">{esc(txt)}</w:t></w:r></w:p>')
            body.append(pagebreak())
        elif kind == 'table':
            body.append(table_xml(val))
            body.append('<w:p><w:pPr><w:spacing w:after="0"/></w:pPr></w:p>')

    body_xml = ''.join(body)
    sect = ('<w:sectPr><w:pgSz w:w="11906" w:h="16838"/>'
            '<w:pgMar w:top="1418" w:right="1134" w:bottom="1418" w:left="1701" '
            'w:header="708" w:footer="708" w:gutter="0"/>'
            '<w:cols w:space="708"/></w:sectPr>')
    document = ('<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
        '<w:document xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main" '
        'xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships">'
        f'<w:body>{body_xml}{sect}</w:body></w:document>')

    styles = STYLES
    content_types = ('<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
        '<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types">'
        '<Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/>'
        '<Default Extension="xml" ContentType="application/xml"/>'
        '<Override PartName="/word/document.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.document.main+xml"/>'
        '<Override PartName="/word/styles.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.styles+xml"/>'
        '</Types>')
    rels = ('<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
        '<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">'
        '<Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument" Target="word/document.xml"/>'
        '</Relationships>')
    doc_rels = ('<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
        '<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">'
        '<Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/styles" Target="styles.xml"/>'
        '</Relationships>')

    with zipfile.ZipFile(out_path, 'w', zipfile.ZIP_DEFLATED) as z:
        z.writestr('[Content_Types].xml', content_types)
        z.writestr('_rels/.rels', rels)
        z.writestr('word/document.xml', document)
        z.writestr('word/styles.xml', styles)
        z.writestr('word/_rels/document.xml.rels', doc_rels)
    print(f"Wrote {out_path}")

STYLES = ('<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
    '<w:styles xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main">'
    '<w:docDefaults><w:rPrDefault><w:rPr>'
    '<w:rFonts w:ascii="Times New Roman" w:hAnsi="Times New Roman" w:cs="Times New Roman"/>'
    '<w:sz w:val="24"/><w:szCs w:val="24"/></w:rPr></w:rPrDefault>'
    '<w:pPrDefault><w:pPr><w:spacing w:after="160" w:line="360" w:lineRule="auto"/></w:pPr></w:pPrDefault>'
    '</w:docDefaults>'
    '<w:style w:type="paragraph" w:default="1" w:styleId="Normal"><w:name w:val="Normal"/>'
    '<w:rPr><w:sz w:val="24"/></w:rPr></w:style>'
    '<w:style w:type="paragraph" w:styleId="BodyText"><w:name w:val="Body Text"/>'
    '<w:pPr><w:spacing w:after="160" w:line="360" w:lineRule="auto"/><w:ind w:firstLine="567"/><w:jc w:val="both"/></w:pPr>'
    '<w:rPr><w:sz w:val="24"/></w:rPr></w:style>'
    '<w:style w:type="paragraph" w:styleId="Heading1"><w:name w:val="heading 1"/>'
    '<w:basedOn w:val="Normal"/><w:next w:val="BodyText"/>'
    '<w:pPr><w:keepNext/><w:pageBreakBefore/><w:spacing w:before="240" w:after="240" w:line="360" w:lineRule="auto"/><w:jc w:val="center"/><w:outlineLvl w:val="0"/></w:pPr>'
    '<w:rPr><w:b/><w:caps/><w:sz w:val="28"/></w:rPr></w:style>'
    '<w:style w:type="paragraph" w:styleId="Heading2"><w:name w:val="heading 2"/>'
    '<w:basedOn w:val="Normal"/><w:next w:val="BodyText"/>'
    '<w:pPr><w:keepNext/><w:spacing w:before="240" w:after="120" w:line="360" w:lineRule="auto"/><w:outlineLvl w:val="1"/></w:pPr>'
    '<w:rPr><w:b/><w:sz w:val="26"/></w:rPr></w:style>'
    '<w:style w:type="paragraph" w:styleId="Heading3"><w:name w:val="heading 3"/>'
    '<w:basedOn w:val="Normal"/><w:next w:val="BodyText"/>'
    '<w:pPr><w:keepNext/><w:spacing w:before="160" w:after="80" w:line="360" w:lineRule="auto"/><w:outlineLvl w:val="2"/></w:pPr>'
    '<w:rPr><w:b/><w:i/><w:sz w:val="24"/></w:rPr></w:style>'
    '<w:style w:type="paragraph" w:styleId="Caption"><w:name w:val="caption"/>'
    '<w:basedOn w:val="Normal"/>'
    '<w:pPr><w:spacing w:before="0" w:after="160" w:line="240" w:lineRule="auto"/><w:jc w:val="center"/></w:pPr>'
    '<w:rPr><w:i/><w:sz w:val="20"/></w:rPr></w:style>'
    '</w:styles>')

if __name__ == '__main__':
    src = sys.argv[1] if len(sys.argv) > 1 else 'thesis.md'
    out = sys.argv[2] if len(sys.argv) > 2 else 'thesis.docx'
    with open(src, 'r') as f:
        build(f.read(), out)
