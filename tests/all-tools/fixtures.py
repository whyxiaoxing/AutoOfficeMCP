# -*- coding: utf-8 -*-
"""测试夹具生成（仅标准库）。

生成内容：
- image.png：渐变 PNG，用于 Word/PPT 插图。
- data.csv：Excel 导入用 CSV。
- base.docx：带标题、正文、表格的 Word 基线。
- base.pptx：带两页文本的 PowerPoint 基线。
- blank.docx / blank.pptx：场景 A 的全新最小文档。

Excel 基线由 prepare_fixtures.py 通过 MCP 工具创建（excel_create_workbook），
因为 XLSX 图表/批注/命名区域用原始 OOXML 手写维护成本过高。
"""

import os
import struct
import zipfile
import zlib


# ---------------------------------------------------------------- basic files
def write_png(path, width=96, height=64):
    """写入 RGB 渐变 PNG（无第三方库）。"""
    rows = []
    for y in range(height):
        row = bytearray([0])  # filter type 0
        for x in range(width):
            row.append((x * 255) // max(1, width - 1))       # R
            row.append((y * 255) // max(1, height - 1))      # G
            row.append(160)                                  # B
        rows.append(bytes(row))
    raw = b"".join(rows)

    def chunk(tag, payload):
        data = tag + payload
        return struct.pack(">I", len(payload)) + data + struct.pack(">I", zlib.crc32(data) & 0xFFFFFFFF)

    png = b"\x89PNG\r\n\x1a\n"
    png += chunk(b"IHDR", struct.pack(">IIBBBBB", width, height, 8, 2, 0, 0, 0))
    png += chunk(b"IDAT", zlib.compress(raw, 9))
    png += chunk(b"IEND", b"")
    _ensure_parent(path)
    with open(path, "wb") as handle:
        handle.write(png)
    return path


def write_csv(path, rows):
    _ensure_parent(path)
    with open(path, "w", encoding="utf-8", newline="") as handle:
        for row in rows:
            handle.write(",".join(_csv_cell(value) for value in row))
            handle.write("\r\n")
    return path


def _csv_cell(value):
    text = "" if value is None else str(value)
    if "," in text or "\"" in text or "\n" in text:
        return "\"" + text.replace("\"", "\"\"") + "\""
    return text


def _ensure_parent(path):
    parent = os.path.dirname(os.path.abspath(path))
    if parent and not os.path.isdir(parent):
        os.makedirs(parent)


def _zip_write(path, entries):
    _ensure_parent(path)
    with zipfile.ZipFile(path, "w", zipfile.ZIP_DEFLATED) as archive:
        for name, data in entries:
            if isinstance(data, str):
                data = data.encode("utf-8")
            archive.writestr(name, data)


def _xml_escape(text):
    return (str(text).replace("&", "&amp;").replace("<", "&lt;")
            .replace(">", "&gt;").replace("\"", "&quot;"))


# --------------------------------------------------------------------- DOCX
_CONTENT_TYPES_DOCX = """<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types">
<Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/>
<Default Extension="xml" ContentType="application/xml"/>
<Default Extension="png" ContentType="image/png"/>
<Override PartName="/word/document.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.document.main+xml"/>
<Override PartName="/word/styles.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.styles+xml"/>
<Override PartName="/docProps/core.xml" ContentType="application/vnd.openxmlformats-package.core-properties+xml"/>
<Override PartName="/docProps/app.xml" ContentType="application/vnd.openxmlformats-officedocument.extended-properties+xml"/>
</Types>"""

_ROOT_RELS = """<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">
<Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument" Target="{document}"/>
<Relationship Id="rId2" Type="http://schemas.openxmlformats.org/package/2006/relationships/metadata/core-properties" Target="docProps/core.xml"/>
<Relationship Id="rId3" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/extended-properties" Target="docProps/app.xml"/>
</Relationships>"""

_DOC_RELS = """<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">
<Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/styles" Target="styles.xml"/>
</Relationships>"""

_CORE_PROPS = """<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<cp:coreProperties xmlns:cp="http://schemas.openxmlformats.org/package/2006/metadata/core-properties" xmlns:dc="http://purl.org/dc/elements/1.1/" xmlns:dcterms="http://purl.org/dc/terms/" xmlns:xsi="http://www.w3.org/2001/XMLSchema-instance">
<dc:title>AutoOfficeMCP Test Fixture</dc:title>
<dc:creator>AutoOfficeMCP Tests</dc:creator>
<cp:lastModifiedBy>AutoOfficeMCP Tests</cp:lastModifiedBy>
</cp:coreProperties>"""

_APP_PROPS = """<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<Properties xmlns="http://schemas.openxmlformats.org/officeDocument/2006/extended-properties" xmlns:vt="http://schemas.openxmlformats.org/officeDocument/2006/docPropsVTypes">
<Application>AutoOfficeMCP Tests</Application>
</Properties>"""

_STYLES_DOCX = """<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<w:styles xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main">
<w:docDefaults>
<w:rPrDefault><w:rPr><w:rFonts w:ascii="Calibri" w:eastAsia="Microsoft YaHei" w:hAnsi="Calibri"/><w:sz w:val="22"/></w:rPr></w:rPrDefault>
<w:pPrDefault><w:pPr><w:spacing w:after="120" w:line="264" w:lineRule="auto"/></w:pPr></w:pPrDefault>
</w:docDefaults>
<w:style w:type="paragraph" w:default="1" w:styleId="Normal"><w:name w:val="Normal"/><w:qFormat/></w:style>
<w:style w:type="paragraph" w:styleId="Heading1"><w:name w:val="heading 1"/><w:basedOn w:val="Normal"/><w:next w:val="Normal"/><w:uiPriority w:val="9"/><w:qFormat/><w:pPr><w:keepNext/><w:outlineLvl w:val="0"/></w:pPr><w:rPr><w:b/><w:sz w:val="32"/></w:rPr></w:style>
<w:style w:type="paragraph" w:styleId="Heading2"><w:name w:val="heading 2"/><w:basedOn w:val="Normal"/><w:next w:val="Normal"/><w:uiPriority w:val="9"/><w:qFormat/><w:pPr><w:keepNext/><w:outlineLvl w:val="1"/></w:pPr><w:rPr><w:b/><w:sz w:val="28"/></w:rPr></w:style>
<w:style w:type="paragraph" w:styleId="Heading3"><w:name w:val="heading 3"/><w:basedOn w:val="Normal"/><w:next w:val="Normal"/><w:uiPriority w:val="9"/><w:qFormat/><w:pPr><w:keepNext/><w:outlineLvl w:val="2"/></w:pPr><w:rPr><w:b/><w:sz w:val="24"/></w:rPr></w:style>
<w:style w:type="paragraph" w:styleId="Caption"><w:name w:val="caption"/><w:basedOn w:val="Normal"/><w:qFormat/><w:rPr><w:sz w:val="18"/><w:i/></w:rPr></w:style>
<w:style w:type="table" w:styleId="TableGrid"><w:name w:val="Table Grid"/><w:tblPr><w:tblBorders><w:top w:val="single" w:sz="4" w:color="auto"/><w:left w:val="single" w:sz="4" w:color="auto"/><w:bottom w:val="single" w:sz="4" w:color="auto"/><w:right w:val="single" w:sz="4" w:color="auto"/><w:insideH w:val="single" w:sz="4" w:color="auto"/><w:insideV w:val="single" w:sz="4" w:color="auto"/></w:tblBorders></w:tblPr></w:style>
</w:styles>"""


def _doc_paragraph(text, style=None):
    ppr = ""
    if style:
        ppr = "<w:pPr><w:pStyle w:val=\"%s\"/></w:pPr>" % _xml_escape(style)
    run = ""
    if text is not None and text != "":
        run = "<w:r><w:t xml:space=\"preserve\">%s</w:t></w:r>" % _xml_escape(text)
    return "<w:p>%s%s</w:p>" % (ppr, run)


def _doc_cell(text, width=2400):
    return ("<w:tc><w:tcPr><w:tcW w:w=\"%d\" w:type=\"dxa\"/></w:tcPr>%s</w:tc>"
            % (width, _doc_paragraph(text)))


def _doc_table(rows):
    grid = "".join("<w:gridCol w:w=\"%d\"/>" % 2400 for _ in rows[0])
    body = []
    for row in rows:
        body.append("<w:tr>%s</w:tr>" % "".join(_doc_cell(value) for value in row))
    borders = ("<w:tblBorders>"
               "<w:top w:val=\"single\" w:sz=\"4\" w:color=\"auto\"/>"
               "<w:left w:val=\"single\" w:sz=\"4\" w:color=\"auto\"/>"
               "<w:bottom w:val=\"single\" w:sz=\"4\" w:color=\"auto\"/>"
               "<w:right w:val=\"single\" w:sz=\"4\" w:color=\"auto\"/>"
               "<w:insideH w:val=\"single\" w:sz=\"4\" w:color=\"auto\"/>"
               "<w:insideV w:val=\"single\" w:sz=\"4\" w:color=\"auto\"/>"
               "</w:tblBorders>")
    return ("<w:tbl><w:tblPr><w:tblW w:w=\"0\" w:type=\"auto\"/>%s</w:tblPr>"
            "<w:tblGrid>%s</w:tblGrid>%s</w:tbl>" % (borders, grid, "".join(body)))


def _doc_document(body_xml):
    return """<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<w:document xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships">
<w:body>%s<w:sectPr><w:pgSz w:w="11906" w:h="16838"/><w:pgMar w:top="1440" w:right="1440" w:bottom="1440" w:left="1440" w:header="720" w:footer="720" w:gutter="0"/></w:sectPr></w:body>
</w:document>""" % body_xml


def make_blank_docx(path):
    """场景 A：全新 Word 文档（1 个空段落）。"""
    entries = [
        ("[Content_Types].xml", _CONTENT_TYPES_DOCX),
        ("_rels/.rels", _ROOT_RELS.format(document="word/document.xml")),
        ("word/document.xml", _doc_document(_doc_paragraph(""))),
        ("word/styles.xml", _STYLES_DOCX),
        ("word/_rels/document.xml.rels", _DOC_RELS),
        ("docProps/core.xml", _CORE_PROPS),
        ("docProps/app.xml", _APP_PROPS),
    ]
    _zip_write(path, entries)
    return path


def make_base_docx(path):
    """场景 B：带标题/正文/表格/多样段落的 Word 基线。"""
    body = "".join([
        _doc_paragraph("AutoOfficeMCP Base Document", "Heading1"),
        _doc_paragraph("Alpha paragraph for testing."),
        _doc_paragraph("Second paragraph with duplicate text."),
        _doc_paragraph("Third paragraph for editing."),
        _doc_paragraph("中文ABC测试,标点."),
        _doc_paragraph("第一章 测试章节"),
        _doc_table([
            ["Name", "Q1", "Q2"],
            ["Alpha", "10", "20"],
            ["Beta", "30", "40"],
        ]),
        _doc_paragraph("Paragraph after the base table."),
        _doc_paragraph(""),
    ])
    entries = [
        ("[Content_Types].xml", _CONTENT_TYPES_DOCX),
        ("_rels/.rels", _ROOT_RELS.format(document="word/document.xml")),
        ("word/document.xml", _doc_document(body)),
        ("word/styles.xml", _STYLES_DOCX),
        ("word/_rels/document.xml.rels", _DOC_RELS),
        ("docProps/core.xml", _CORE_PROPS),
        ("docProps/app.xml", _APP_PROPS),
    ]
    _zip_write(path, entries)
    return path


# --------------------------------------------------------------------- PPTX
_CONTENT_TYPES_PPTX_HEAD = """<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types">
<Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/>
<Default Extension="xml" ContentType="application/xml"/>
<Default Extension="png" ContentType="image/png"/>
<Default Extension="jpeg" ContentType="image/jpeg"/>
<Override PartName="/ppt/presentation.xml" ContentType="application/vnd.openxmlformats-officedocument.presentationml.presentation.main+xml"/>
<Override PartName="/ppt/presProps.xml" ContentType="application/vnd.openxmlformats-officedocument.presentationml.presProps+xml"/>
<Override PartName="/ppt/viewProps.xml" ContentType="application/vnd.openxmlformats-officedocument.presentationml.viewProps+xml"/>
<Override PartName="/ppt/tableStyles.xml" ContentType="application/vnd.openxmlformats-officedocument.presentationml.tableStyles+xml"/>
<Override PartName="/ppt/theme/theme1.xml" ContentType="application/vnd.openxmlformats-officedocument.theme+xml"/>
<Override PartName="/ppt/slideMasters/slideMaster1.xml" ContentType="application/vnd.openxmlformats-officedocument.presentationml.slideMaster+xml"/>
<Override PartName="/ppt/slideLayouts/slideLayout1.xml" ContentType="application/vnd.openxmlformats-officedocument.presentationml.slideLayout+xml"/>
"""
_CONTENT_TYPES_PPTX_TAIL = """<Override PartName="/docProps/core.xml" ContentType="application/vnd.openxmlformats-package.core-properties+xml"/>
<Override PartName="/docProps/app.xml" ContentType="application/vnd.openxmlformats-officedocument.extended-properties+xml"/>
</Types>"""

_PPT_THEME = """<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<a:theme xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main" name="Office Theme">
<a:themeElements>
<a:clrScheme name="Office">
<a:dk1><a:sysClr val="windowText" lastClr="000000"/></a:dk1>
<a:lt1><a:sysClr val="window" lastClr="FFFFFF"/></a:lt1>
<a:dk2><a:srgbClr val="44546A"/></a:dk2>
<a:lt2><a:srgbClr val="E7E6E6"/></a:lt2>
<a:accent1><a:srgbClr val="4472C4"/></a:accent1>
<a:accent2><a:srgbClr val="ED7D31"/></a:accent2>
<a:accent3><a:srgbClr val="A5A5A5"/></a:accent3>
<a:accent4><a:srgbClr val="FFC000"/></a:accent4>
<a:accent5><a:srgbClr val="5B9BD5"/></a:accent5>
<a:accent6><a:srgbClr val="70AD47"/></a:accent6>
<a:hlink><a:srgbClr val="0563C1"/></a:hlink>
<a:folHlink><a:srgbClr val="954F72"/></a:folHlink>
</a:clrScheme>
<a:fontScheme name="Office">
<a:majorFont><a:latin typeface="Calibri Light"/><a:ea typeface=""/><a:cs typeface=""/></a:majorFont>
<a:minorFont><a:latin typeface="Calibri"/><a:ea typeface=""/><a:cs typeface=""/></a:minorFont>
</a:fontScheme>
<a:fmtScheme name="Office">
<a:fillStyleLst>
<a:solidFill><a:schemeClr val="phClr"/></a:solidFill>
<a:solidFill><a:schemeClr val="phClr"><a:tint val="50000"/></a:schemeClr></a:solidFill>
<a:solidFill><a:schemeClr val="phClr"><a:shade val="50000"/></a:schemeClr></a:solidFill>
</a:fillStyleLst>
<a:lnStyleLst>
<a:ln w="6350" cap="flat" cmpd="sng" algn="ctr"><a:solidFill><a:schemeClr val="phClr"/></a:solidFill><a:prstDash val="solid"/></a:ln>
<a:ln w="12700" cap="flat" cmpd="sng" algn="ctr"><a:solidFill><a:schemeClr val="phClr"/></a:solidFill><a:prstDash val="solid"/></a:ln>
<a:ln w="19050" cap="flat" cmpd="sng" algn="ctr"><a:solidFill><a:schemeClr val="phClr"/></a:solidFill><a:prstDash val="solid"/></a:ln>
</a:lnStyleLst>
<a:effectStyleLst>
<a:effectStyle><a:effectLst/></a:effectStyle>
<a:effectStyle><a:effectLst/></a:effectStyle>
<a:effectStyle><a:effectLst/></a:effectStyle>
</a:effectStyleLst>
<a:bgFillStyleLst>
<a:solidFill><a:schemeClr val="phClr"/></a:solidFill>
<a:solidFill><a:schemeClr val="phClr"><a:tint val="50000"/></a:schemeClr></a:solidFill>
<a:solidFill><a:schemeClr val="phClr"><a:shade val="50000"/></a:schemeClr></a:solidFill>
</a:bgFillStyleLst>
</a:fmtScheme>
</a:themeElements>
</a:theme>"""

_PPT_SLIDE_MASTER = """<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<p:sldMaster xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships" xmlns:p="http://schemas.openxmlformats.org/presentationml/2006/main">
<p:cSld>
<p:bg><p:bgRef idx="1001"><a:schemeClr val="bg1"/></p:bgRef></p:bg>
<p:spTree>
<p:nvGrpSpPr><p:cNvPr id="1" name=""/><p:cNvGrpSpPr/><p:nvPr/></p:nvGrpSpPr>
<p:grpSpPr><a:xfrm><a:off x="0" y="0"/><a:ext cx="0" cy="0"/><a:chOff x="0" y="0"/><a:chExt cx="0" cy="0"/></a:xfrm></p:grpSpPr>
</p:spTree>
</p:cSld>
<p:clrMap bg1="lt1" tx1="dk1" bg2="lt2" tx2="dk2" accent1="accent1" accent2="accent2" accent3="accent3" accent4="accent4" accent5="accent5" accent6="accent6" hlink="hlink" folHlink="folHlink"/>
<p:sldLayoutIdLst><p:sldLayoutId id="2147483649" r:id="rId1"/></p:sldLayoutIdLst>
<p:txStyles>
<p:titleStyle><a:lvl1pPr><a:defRPr sz="4400"/></a:lvl1pPr></p:titleStyle>
<p:bodyStyle><a:lvl1pPr><a:defRPr sz="2000"/></a:lvl1pPr></p:bodyStyle>
<p:otherStyle><a:lvl1pPr><a:defRPr sz="1800"/></a:lvl1pPr></p:otherStyle>
</p:txStyles>
</p:sldMaster>"""

_PPT_SLIDE_LAYOUT = """<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<p:sldLayout xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships" xmlns:p="http://schemas.openxmlformats.org/presentationml/2006/main" type="blank" preserve="1">
<p:cSld name="Blank">
<p:spTree>
<p:nvGrpSpPr><p:cNvPr id="1" name=""/><p:cNvGrpSpPr/><p:nvPr/></p:nvGrpSpPr>
<p:grpSpPr><a:xfrm><a:off x="0" y="0"/><a:ext cx="0" cy="0"/><a:chOff x="0" y="0"/><a:chExt cx="0" cy="0"/></a:xfrm></p:grpSpPr>
</p:spTree>
</p:cSld>
<p:clrMapOvr><a:masterClrMapping/></p:clrMapOvr>
</p:sldLayout>"""


def _ppt_text_shape(shape_id, name, text, x, y, cx, cy, size=2800, bold=False):
    return ("""<p:sp>
<p:nvSpPr><p:cNvPr id="%d" name="%s"/><p:cNvSpPr txBox="1"/><p:nvPr/></p:nvSpPr>
<p:spPr><a:xfrm><a:off x="%d" y="%d"/><a:ext cx="%d" cy="%d"/></a:xfrm><a:prstGeom prst="rect"><a:avLst/></a:prstGeom><a:noFill/><a:ln><a:noFill/></a:ln></p:spPr>
<p:txBody><a:bodyPr wrap="square"/><a:lstStyle/>
<a:p><a:r><a:rPr lang="zh-CN" sz="%d" b="%d"/><a:t>%s</a:t></a:r></a:p>
</p:txBody>
</p:sp>""" % (shape_id, _xml_escape(name), x, y, cx, cy, size, 1 if bold else 0,
                   _xml_escape(text)))


def _ppt_slide_xml(shapes_xml):
    return """<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<p:sld xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships" xmlns:p="http://schemas.openxmlformats.org/presentationml/2006/main">
<p:cSld>
<p:spTree>
<p:nvGrpSpPr><p:cNvPr id="1" name=""/><p:cNvGrpSpPr/><p:nvPr/></p:nvGrpSpPr>
<p:grpSpPr><a:xfrm><a:off x="0" y="0"/><a:ext cx="0" cy="0"/><a:chOff x="0" y="0"/><a:chExt cx="0" cy="0"/></a:xfrm></p:grpSpPr>
%s
</p:spTree>
</p:cSld>
<p:clrMapOvr><a:masterClrMapping/></p:clrMapOvr>
</p:sld>""" % shapes_xml


_PPT_SLIDE_RELS = """<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">
<Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/slideLayout" Target="../slideLayouts/slideLayout1.xml"/>
</Relationships>"""


def make_pptx(path, slide_texts):
    """生成 N 页 PPTX；每页 slide_texts[i] = (title, body) 或 None（空白页）。"""
    count = max(1, len(slide_texts))
    content_types = [_CONTENT_TYPES_PPTX_HEAD]
    for index in range(count):
        content_types.append(
            "<Override PartName=\"/ppt/slides/slide%d.xml\" ContentType=\"application/vnd.openxmlformats-officedocument.presentationml.slide+xml\"/>\n"
            % (index + 1))
    content_types.append(_CONTENT_TYPES_PPTX_TAIL)

    slide_ids = "".join(
        "<p:sldId id=\"%d\" r:id=\"rId%d\"/>" % (256 + index, index + 2)
        for index in range(count))
    presentation = """<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<p:presentation xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships" xmlns:p="http://schemas.openxmlformats.org/presentationml/2006/main">
<p:sldMasterIdLst><p:sldMasterId id="2147483648" r:id="rId1"/></p:sldMasterIdLst>
<p:sldIdLst>%s</p:sldIdLst>
<p:sldSz cx="9144000" cy="6858000" type="screen4x3"/>
<p:notesSz cx="6858000" cy="9144000"/>
</p:presentation>""" % slide_ids

    rels = [
        "<Relationship Id=\"rId1\" Type=\"http://schemas.openxmlformats.org/officeDocument/2006/relationships/slideMaster\" Target=\"slideMasters/slideMaster1.xml\"/>"
    ]
    for index in range(count):
        rels.append(
            "<Relationship Id=\"rId%d\" Type=\"http://schemas.openxmlformats.org/officeDocument/2006/relationships/slide\" Target=\"slides/slide%d.xml\"/>"
            % (index + 2, index + 1))
    tail = [
        ("presProps", "presProps.xml"),
        ("viewProps", "viewProps.xml"),
        ("theme", "theme/theme1.xml"),
        ("tableStyles", "tableStyles.xml"),
    ]
    for offset, (kind, target) in enumerate(tail):
        rels.append(
            "<Relationship Id=\"rId%d\" Type=\"http://schemas.openxmlformats.org/officeDocument/2006/relationships/%s\" Target=\"%s\"/>"
            % (count + 2 + offset, kind, target))
    presentation_rels = (
        "<?xml version=\"1.0\" encoding=\"UTF-8\" standalone=\"yes\"?>\n"
        "<Relationships xmlns=\"http://schemas.openxmlformats.org/package/2006/relationships\">%s</Relationships>"
        % "".join(rels))

    entries = [
        ("[Content_Types].xml", "".join(content_types)),
        ("_rels/.rels", _ROOT_RELS.format(document="ppt/presentation.xml")),
        ("ppt/presentation.xml", presentation),
        ("ppt/_rels/presentation.xml.rels", presentation_rels),
        ("ppt/presProps.xml", "<?xml version=\"1.0\" encoding=\"UTF-8\" standalone=\"yes\"?>\n<p:presentationPr xmlns:a=\"http://schemas.openxmlformats.org/drawingml/2006/main\" xmlns:r=\"http://schemas.openxmlformats.org/officeDocument/2006/relationships\" xmlns:p=\"http://schemas.openxmlformats.org/presentationml/2006/main\"/>"),
        ("ppt/viewProps.xml", "<?xml version=\"1.0\" encoding=\"UTF-8\" standalone=\"yes\"?>\n<p:viewPr xmlns:a=\"http://schemas.openxmlformats.org/drawingml/2006/main\" xmlns:r=\"http://schemas.openxmlformats.org/officeDocument/2006/relationships\" xmlns:p=\"http://schemas.openxmlformats.org/presentationml/2006/main\"/>"),
        ("ppt/tableStyles.xml", "<?xml version=\"1.0\" encoding=\"UTF-8\" standalone=\"yes\"?>\n<a:tblStyleLst xmlns:a=\"http://schemas.openxmlformats.org/drawingml/2006/main\" def=\"{5C22544A-7EE6-4342-B048-85BDC9FD1C3A}\"/>"),
        ("ppt/theme/theme1.xml", _PPT_THEME),
        ("ppt/slideMasters/slideMaster1.xml", _PPT_SLIDE_MASTER),
        ("ppt/slideMasters/_rels/slideMaster1.xml.rels",
         "<?xml version=\"1.0\" encoding=\"UTF-8\" standalone=\"yes\"?>\n<Relationships xmlns=\"http://schemas.openxmlformats.org/package/2006/relationships\"><Relationship Id=\"rId1\" Type=\"http://schemas.openxmlformats.org/officeDocument/2006/relationships/slideLayout\" Target=\"../slideLayouts/slideLayout1.xml\"/><Relationship Id=\"rId2\" Type=\"http://schemas.openxmlformats.org/officeDocument/2006/relationships/theme\" Target=\"../theme/theme1.xml\"/></Relationships>"),
        ("ppt/slideLayouts/slideLayout1.xml", _PPT_SLIDE_LAYOUT),
        ("ppt/slideLayouts/_rels/slideLayout1.xml.rels",
         "<?xml version=\"1.0\" encoding=\"UTF-8\" standalone=\"yes\"?>\n<Relationships xmlns=\"http://schemas.openxmlformats.org/package/2006/relationships\"><Relationship Id=\"rId1\" Type=\"http://schemas.openxmlformats.org/officeDocument/2006/relationships/slideMaster\" Target=\"../slideMasters/slideMaster1.xml\"/></Relationships>"),
        ("docProps/core.xml", _CORE_PROPS),
        ("docProps/app.xml", _APP_PROPS),
    ]

    for index in range(count):
        text = slide_texts[index] if index < len(slide_texts) else None
        if text:
            title, body = text
            shapes = _ppt_text_shape(2, "Title %d" % (index + 1), title,
                                     457200, 274638, 8229600, 1143000, 3200, True)
            shapes += _ppt_text_shape(3, "Body %d" % (index + 1), body,
                                      457200, 1600200, 8229600, 4525963, 2000, False)
        else:
            shapes = ""
        entries.append(("ppt/slides/slide%d.xml" % (index + 1), _ppt_slide_xml(shapes)))
        entries.append(("ppt/slides/_rels/slide%d.xml.rels" % (index + 1), _PPT_SLIDE_RELS))

    _zip_write(path, entries)
    return path


def make_blank_pptx(path):
    """场景 A：全新 PPT（1 张空白幻灯片）。"""
    return make_pptx(path, [None])


def make_base_pptx(path):
    """场景 B：2 页 PPT 基线（每页有标题/正文）。"""
    return make_pptx(path, [
        ("AutoOfficeMCP Base Deck", "Slide one body: Alpha content for testing."),
        ("Second Slide", "Slide two body: Beta content for editing."),
    ])


def convert_potx_to_pptx(source, target):
    """把 PowerPoint 模板（.potx）转换为主演示文稿（.pptx）。

    两者 OPC 结构一致，唯一硬性差异是主部件内容类型；同时修正 app.xml 的
    PresentationFormat，避免 PowerPoint 以“扩展名已更改”拒绝打开。
    """
    import re
    with zipfile.ZipFile(source, "r") as archive:
        entries = {name: archive.read(name) for name in archive.namelist()}
    content_types = entries["[Content_Types].xml"].decode("utf-8")
    content_types = content_types.replace(
        "application/vnd.openxmlformats-officedocument.presentationml.template.main+xml",
        "application/vnd.openxmlformats-officedocument.presentationml.presentation.main+xml")
    entries["[Content_Types].xml"] = content_types.encode("utf-8")
    if "docProps/app.xml" in entries:
        app = entries["docProps/app.xml"].decode("utf-8")
        app = re.sub(r"<PresentationFormat>.*?</PresentationFormat>",
                     "<PresentationFormat>Widescreen</PresentationFormat>", app)
        entries["docProps/app.xml"] = app.encode("utf-8")
    _ensure_parent(target)
    with zipfile.ZipFile(target, "w", zipfile.ZIP_DEFLATED) as archive:
        for name, data in entries.items():
            archive.writestr(name, data)
    return target


# ------------------------------------------------------------------ CSV/PNG
def make_base_csv(path):
    return write_csv(path, [
        ["Name", "Q1", "Q2"],
        ["Alpha", "10", "20"],
        ["Beta", "30", "40"],
        ["Gamma", "50", "60"],
    ])


def make_base_image(path):
    return write_png(path, 96, 64)
