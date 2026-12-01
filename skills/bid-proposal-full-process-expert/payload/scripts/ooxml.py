# -*- coding: utf-8 -*-
"""
ooxml.py —— 纯标准库 .docx 构造助手（零外部依赖，不出本机）
提供段落/标题/表格/项目符号/分页等助手，以及 assemble_docx() 打包函数。
仅用 zipfile + OOXML，不依赖 python-docx / lxml。
"""
import zipfile, html, datetime

PLOC = "【待填】"  # 默认占位符


def esc(s):
    return html.escape(str(s), quote=True)


def run(text, bold=False, size=None, color=None, italic=False):
    rpr = ["<w:rPr>"]
    rpr.append('<w:rFonts w:ascii="宋体" w:hAnsi="宋体" w:eastAsia="宋体"/>')
    if bold:
        rpr.append("<w:b/>")
    if italic:
        rpr.append("<w:i/>")
    if color:
        rpr.append('<w:color w:val="%s"/>' % color)
    if size:
        rpr.append('<w:sz w:val="%d"/><w:szCs w:val="%d"/>' % (size, size))
    rpr.append("</w:rPr>")
    return "<w:r>%s<w:t xml:space=\"preserve\">%s</w:t></w:r>" % ("".join(rpr), esc(text))


def para(text="", bold=False, size=None, style=None, align=None, color=None,
         italic=False, space_before=0, space_after=120):
    ppr = ["<w:pPr>"]
    if style:
        ppr.append('<w:pStyle w:val="%s"/>' % style)
    if align:
        ppr.append('<w:jc w:val="%s"/>' % align)
    spc = []
    if space_before:
        spc.append('w:before="%d"' % space_before)
    if space_after is not None:
        spc.append('w:after="%d"' % space_after)
    ppr.append("<w:spacing %s/>" % " ".join(spc))
    ppr.append("</w:pPr>")
    body = run(text, bold=bold, size=size, color=color, italic=italic) if text != "" else ""
    return "<w:p>%s%s</w:p>" % ("".join(ppr), body)


def heading(text, level=1, color="1F3864"):
    sz = 32 if level == 1 else 26 if level == 2 else 22
    return para(text, bold=True, size=sz, style=("Heading%d" % level), color=color,
                space_before=240, space_after=120)


def rich_para(runs, align=None, space_after=120, style=None):
    ppr = ["<w:pPr>"]
    if style:
        ppr.append('<w:pStyle w:val="%s"/>' % style)
    if align:
        ppr.append('<w:jc w:val="%s"/>' % align)
    ppr.append('<w:spacing w:after="%d"/>' % space_after)
    ppr.append("</w:pPr>")
    return "<w:p>%s%s</w:p>" % ("".join(ppr), "".join(runs))


def bullet(text, bold_lead=None):
    ppr = ('<w:pPr><w:numPr><w:ilvl w:val="0"/><w:numId w:val="1"/></w:numPr>'
           '<w:spacing w:after="60"/></w:pPr>')
    if bold_lead:
        return "<w:p>%s%s%s</w:p>" % (ppr, run(bold_lead, bold=True), run(text))
    return "<w:p>%s%s</w:p>" % (ppr, run(text))


def table(rows, header=True, col_align=None):
    ncol = max(len(r) for r in rows)
    grid = "".join('<w:gridCol w:w="%d"/>' % (int(9000 / ncol)) for _ in range(ncol))
    out = ['<w:tbl><w:tblPr>'
           '<w:tblW w:w="0" w:type="auto"/>'
           '<w:tblBorders>'
           '<w:top w:val="single" w:sz="4" w:space="0" w:color="999999"/>'
           '<w:left w:val="single" w:sz="4" w:space="0" w:color="999999"/>'
           '<w:bottom w:val="single" w:sz="4" w:space="0" w:color="999999"/>'
           '<w:right w:val="single" w:sz="4" w:space="0" w:color="999999"/>'
           '<w:insideH w:val="single" w:sz="4" w:space="0" w:color="999999"/>'
           '<w:insideV w:val="single" w:sz="4" w:space="0" w:color="999999"/>'
           '</w:tblBorders><w:tblLook w:val="04A0"/></w:tblPr>'
           '<w:tblGrid>%s</w:tblGrid>' % grid]
    for ri, row in enumerate(rows):
        cells = []
        is_head = header and ri == 0
        for ci, cell in enumerate(row):
            shd = '<w:shd w:val="clear" w:color="auto" w:fill="1F3864"/>' if is_head else ''
            align = (col_align or {}).get(ci, "left")
            tcpr = ('<w:tcPr><w:tcW w:w="%d" w:type="dxa"/>%s'
                    '<w:vAlign w:val="center"/></w:tcPr>' % (int(9000 / ncol), shd))
            if isinstance(cell, list):
                inner = "".join(para(c, bold=is_head, size=20, align="left") for c in cell)
            else:
                inner = para(cell, bold=is_head, size=20,
                             color="FFFFFF" if is_head else None, align=align)
            cells.append("<w:tc>%s%s</w:tc>" % (tcpr, inner))
        out.append('<w:tr>%s</w:tr>' % "".join(cells))
    out.append("</w:tbl>")
    out.append(para("", space_after=120))
    return "".join(out)


def page_break():
    return '<w:p><w:r><w:br w:type="page"/></w:r></w:p>'


def assemble_docx(path, body, title, company=""):
    """把 body（w:p / w:tbl 片段串）打包成合法 .docx。"""
    DOCUMENT_XML = (
        '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\n'
        '<w:document xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main" '
        'xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships">'
        '<w:body>' + body +
        '<w:sectPr><w:pgSz w:w="11906" w:h="16838"/>'
        '<w:pgMar w:top="1440" w:right="1440" w:bottom="1440" w:left="1440" '
        'w:header="720" w:footer="720" w:gutter="0"/></w:sectPr>'
        '</w:body></w:document>'
    )
    STYLES_XML = (
        '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\n'
        '<w:styles xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main">'
        '<w:docDefaults><w:rPrDefault><w:rPr>'
        '<w:rFonts w:ascii="宋体" w:hAnsi="宋体" w:eastAsia="宋体" w:cs="宋体"/>'
        '<w:sz w:val="21"/><w:szCs w:val="21"/></w:rPr></w:rPrDefault></w:docDefaults>'
        '<w:style w:type="paragraph" w:default="1" w:styleId="Normal">'
        '<w:name w:val="Normal"/><w:qFormat/></w:style>'
        '<w:style w:type="paragraph" w:styleId="Heading1">'
        '<w:name w:val="heading 1"/><w:basedOn w:val="Normal"/><w:next w:val="Normal"/>'
        '<w:qFormat/><w:pPr><w:keepNext/><w:spacing w:before="240" w:after="120"/>'
        '<w:outlineLvl w:val="0"/></w:pPr>'
        '<w:rPr><w:rFonts w:ascii="黑体" w:eastAsia="黑体"/><w:b/><w:color w:val="1F3864"/></w:rPr></w:style>'
        '<w:style w:type="paragraph" w:styleId="Heading2">'
        '<w:name w:val="heading 2"/><w:basedOn w:val="Normal"/><w:next w:val="Normal"/>'
        '<w:qFormat/><w:pPr><w:keepNext/><w:spacing w:before="200" w:after="100"/>'
        '<w:outlineLvl w:val="1"/></w:pPr>'
        '<w:rPr><w:rFonts w:ascii="黑体" w:eastAsia="黑体"/><w:b/><w:color w:val="1F3864"/></w:rPr></w:style>'
        '<w:style w:type="paragraph" w:styleId="Heading3">'
        '<w:name w:val="heading 3"/><w:basedOn w:val="Normal"/><w:next w:val="Normal"/>'
        '<w:qFormat/><w:pPr><w:keepNext/><w:spacing w:before="160" w:after="80"/>'
        '<w:outlineLvl w:val="2"/></w:pPr>'
        '<w:rPr><w:b/><w:color w:val="2E5496"/></w:rPr></w:style>'
        '</w:styles>'
    )
    NUMBERING_XML = (
        '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\n'
        '<w:numbering xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main">'
        '<w:abstractNum w:abstractNumId="0"><w:lvl w:ilvl="0">'
        '<w:start w:val="1"/><w:numFmt w:val="bullet"/><w:lvlText w:val="•"/>'
        '<w:lvlJc w:val="left"/><w:pPr><w:ind w:left="420" w:hanging="240"/></w:pPr>'
        '<w:rPr><w:rFonts w:ascii="Symbol" w:hAnsi="Symbol" w:hint="default"/></w:rPr>'
        '</w:lvl></w:abstractNum><w:num w:numId="1"><w:abstractNumId w:val="0"/></w:num>'
        '</w:numbering>'
    )
    CONTENT_TYPES = (
        '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\n'
        '<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types">'
        '<Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/>'
        '<Default Extension="xml" ContentType="application/xml"/>'
        '<Override PartName="/word/document.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.document.main+xml"/>'
        '<Override PartName="/word/styles.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.styles+xml"/>'
        '<Override PartName="/word/numbering.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.numbering+xml"/>'
        '<Override PartName="/docProps/core.xml" ContentType="application/vnd.openxmlformats-package.core-properties+xml"/>'
        '<Override PartName="/docProps/app.xml" ContentType="application/vnd.openxmlformats-officedocument.extended-properties+xml"/>'
        '</Types>'
    )
    RELS = (
        '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\n'
        '<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">'
        '<Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument" Target="word/document.xml"/>'
        '<Relationship Id="rId2" Type="http://schemas.openxmlformats.org/package/2006/relationships/metadata/core-properties" Target="docProps/core.xml"/>'
        '<Relationship Id="rId3" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/extended-properties" Target="docProps/app.xml"/>'
        '</Relationships>'
    )
    DOC_RELS = (
        '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\n'
        '<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">'
        '<Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/styles" Target="styles.xml"/>'
        '<Relationship Id="rId2" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/numbering" Target="numbering.xml"/>'
        '</Relationships>'
    )
    NOW = datetime.datetime.now().strftime("%Y-%m-%dT%H:%M:%SZ")
    CORE = (
        '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\n'
        '<cp:coreProperties xmlns:cp="http://schemas.openxmlformats.org/package/2006/metadata/core-properties" '
        'xmlns:dc="http://purl.org/dc/elements/1.1/" xmlns:dcterms="http://purl.org/dc/terms/" '
        'xmlns:xsi="http://www.w3.org/2001/XMLSchema-instance">'
        '<dc:title>%s</dc:title><dc:creator>WorkBuddy 本地隐私版标书</dc:creator>'
        '<cp:lastModifiedBy>WorkBuddy</cp:lastModifiedBy>'
        '<dcterms:created xsi:type="dcterms:W3CDTF">%s</dcterms:created>'
        '<dcterms:modified xsi:type="dcterms:W3CDTF">%s</dcterms:modified>'
        '</cp:coreProperties>' % (esc(title), NOW, NOW)
    )
    APP = (
        '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\n'
        '<Properties xmlns="http://schemas.openxmlformats.org/officeDocument/2006/extended-properties">'
        '<Application>WorkBuddy Local Privacy Bid</Application><Company>%s</Company></Properties>'
        % esc(company)
    )
    with zipfile.ZipFile(path, "w", zipfile.ZIP_DEFLATED) as z:
        z.writestr("[Content_Types].xml", CONTENT_TYPES)
        z.writestr("_rels/.rels", RELS)
        z.writestr("word/document.xml", DOCUMENT_XML)
        z.writestr("word/styles.xml", STYLES_XML)
        z.writestr("word/numbering.xml", NUMBERING_XML)
        z.writestr("word/_rels/document.xml.rels", DOC_RELS)
        z.writestr("docProps/core.xml", CORE)
        z.writestr("docProps/app.xml", APP)
    return path
