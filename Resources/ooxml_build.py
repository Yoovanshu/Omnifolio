#!/usr/bin/env python3
"""Writes small, strictly valid Word and PowerPoint files from a JSON description (stdlib only).

usage: ooxml_build.py build-docx SPEC.json OUT.docx
       ooxml_build.py build-pptx SPEC.json OUT.pptx

The last line on stdout is {"ok": true, ...} or {"ok": false, "error": "..."}.

Word and PowerPoint are far stricter than LibreOffice: child elements must come in the order the
schema lists them, every part needs a content type and every id must be unique. Keep it that way.
"""
import datetime
import json
import os
import re
import struct
import sys
import traceback
import urllib.parse
import zipfile

EMU_PER_PT = 12700

XML_HEAD = '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\n'
NS_R = "http://schemas.openxmlformats.org/officeDocument/2006/relationships"
NS_A = "http://schemas.openxmlformats.org/drawingml/2006/main"
NS_W = "http://schemas.openxmlformats.org/wordprocessingml/2006/main"
NS_P = "http://schemas.openxmlformats.org/presentationml/2006/main"
NS_PIC = "http://schemas.openxmlformats.org/drawingml/2006/picture"
NS_WP = "http://schemas.openxmlformats.org/drawingml/2006/wordprocessingDrawing"
MIME = "application/vnd.openxmlformats-officedocument."

FORBIDDEN = re.compile("[^\t\n\r\u0020-\ud7ff\ue000-\ufffd\U00010000-\U0010ffff]")


def esc(text):
    text = FORBIDDEN.sub("", str(text))
    return text.replace("&", "&amp;").replace("<", "&lt;").replace(">", "&gt;").replace('"', "&quot;")


def relationships(rels):
    """rels: (id, type suffix or full type, target, external)."""
    out = [XML_HEAD, '<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">']
    for rid, kind, target, external in rels:
        if "://" not in kind:
            kind = NS_R + "/" + kind
        out.append('<Relationship Id="%s" Type="%s" Target="%s"%s/>'
                   % (rid, kind, esc(target), ' TargetMode="External"' if external else ""))
    out.append("</Relationships>")
    return "".join(out)


def content_types(overrides):
    out = [XML_HEAD, '<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types">']
    for ext, mime in (("rels", "application/vnd.openxmlformats-package.relationships+xml"),
                      ("xml", "application/xml"), ("png", "image/png"), ("jpeg", "image/jpeg")):
        out.append('<Default Extension="%s" ContentType="%s"/>' % (ext, mime))
    for part, mime in overrides:
        out.append('<Override PartName="/%s" ContentType="%s"/>' % (part, mime))
    out.append("</Types>")
    return "".join(out)


CORE_REL = "http://schemas.openxmlformats.org/package/2006/relationships/metadata/core-properties"
DOC_PROPS_TYPES = [("docProps/core.xml", "application/vnd.openxmlformats-package.core-properties+xml"),
                   ("docProps/app.xml", MIME + "extended-properties+xml")]


def package_rels(main_part):
    return relationships([("rId1", "officeDocument", main_part, False),
                          ("rId2", CORE_REL, "docProps/core.xml", False),
                          ("rId3", "extended-properties", "docProps/app.xml", False)])


def doc_props(title):
    now = datetime.datetime.now(datetime.timezone.utc).strftime("%Y-%m-%dT%H:%M:%SZ")
    core = (XML_HEAD + '<cp:coreProperties xmlns:cp="http://schemas.openxmlformats.org/package/2006/metadata/core-properties" '
            'xmlns:dc="http://purl.org/dc/elements/1.1/" xmlns:dcterms="http://purl.org/dc/terms/" '
            'xmlns:xsi="http://www.w3.org/2001/XMLSchema-instance">'
            '<dc:title>%s</dc:title><dcterms:created xsi:type="dcterms:W3CDTF">%s</dcterms:created>'
            '</cp:coreProperties>' % (esc(title), now))
    app = (XML_HEAD + '<Properties xmlns="http://schemas.openxmlformats.org/officeDocument/2006/extended-properties">'
           '<Application>Word to PDF</Application></Properties>')
    return {"docProps/core.xml": core, "docProps/app.xml": app}


def picture_info(path):
    """(extension, width px, height px) of a PNG or JPEG."""
    with open(path, "rb") as f:
        data = f.read()
    if data.startswith(b"\x89PNG\r\n\x1a\n"):
        w, h = struct.unpack(">II", data[16:24])
        return "png", w, h
    if data.startswith(b"\xff\xd8"):
        i = 2
        while i + 9 < len(data):
            if data[i] != 0xFF:
                i += 1
                continue
            marker = data[i + 1]
            if marker in (0xC0, 0xC1, 0xC2, 0xC3, 0xC5, 0xC6, 0xC7, 0xC9, 0xCA, 0xCB, 0xCD, 0xCE, 0xCF):
                h, w = struct.unpack(">HH", data[i + 5:i + 9])
                return "jpeg", w, h
            if marker == 0xFF:
                i += 1
            elif marker == 0x01 or 0xD0 <= marker <= 0xD9:
                i += 2
            else:
                i += 2 + struct.unpack(">H", data[i + 2:i + 4])[0]
    raise ValueError("not a PNG or JPEG picture: %s" % path)


def write_package(out, parts, media):
    """parts: {name: xml}. media: {name: source path}. Written beside `out` first, so a failure leaves nothing."""
    partial = out + ".part"
    try:
        with zipfile.ZipFile(partial, "w", zipfile.ZIP_DEFLATED) as z:
            z.writestr("[Content_Types].xml", parts.pop("[Content_Types].xml"))
            for name, xml in parts.items():
                z.writestr(name, xml.encode("utf-8", "replace"))
            for name, source in media.items():
                z.write(source, name, zipfile.ZIP_STORED)      # pictures are compressed already
        os.replace(partial, out)
    finally:
        if os.path.exists(partial):
            os.remove(partial)


# -- Word -------------------------------------------------------------------------------------------

PAGE_W, PAGE_H, MARGIN = 11906, 16838, 1134      # A4 with 2 cm margins, in twentieths of a point
TEXT_W = PAGE_W - 2 * MARGIN
TEXT_W_PT, TEXT_H_PT = TEXT_W / 20, (PAGE_H - 2 * MARGIN) / 20
BULLET_NUM = 1


def docx_styles():
    def paragraph(style_id, name, ppr="", rpr="", extra="<w:qFormat/>"):
        return ('<w:style w:type="paragraph" w:styleId="%s"><w:name w:val="%s"/><w:basedOn w:val="Normal"/>'
                '<w:next w:val="Normal"/>%s<w:pPr>%s</w:pPr><w:rPr>%s</w:rPr></w:style>'
                % (style_id, name, extra, ppr, rpr))

    out = [XML_HEAD, '<w:styles xmlns:w="%s">' % NS_W,
           '<w:docDefaults><w:rPrDefault><w:rPr><w:rFonts w:ascii="Calibri" w:hAnsi="Calibri" w:eastAsia="Calibri" '
           'w:cs="Calibri"/><w:sz w:val="22"/><w:szCs w:val="22"/></w:rPr></w:rPrDefault>'
           '<w:pPrDefault><w:pPr><w:spacing w:after="120" w:line="259" w:lineRule="auto"/></w:pPr></w:pPrDefault>'
           '</w:docDefaults>',
           '<w:style w:type="paragraph" w:default="1" w:styleId="Normal"><w:name w:val="Normal"/><w:qFormat/></w:style>']
    for level, size, before, color in ((1, 32, 360, "1F3864"), (2, 26, 240, "2F5496"), (3, 24, 200, "2F5496")):
        out.append(paragraph("Heading%d" % level, "heading %d" % level,
                             '<w:keepNext/><w:keepLines/><w:spacing w:before="%d" w:after="120"/><w:outlineLvl w:val="%d"/>'
                             % (before, level - 1),
                             '<w:b/><w:bCs/><w:color w:val="%s"/><w:sz w:val="%d"/><w:szCs w:val="%d"/>' % (color, size, size)))
    out.append(paragraph("ListBullet", "List Bullet", '<w:numPr><w:numId w:val="%d"/></w:numPr><w:spacing w:after="60"/>' % BULLET_NUM))
    out.append(paragraph("ListNumber", "List Number", '<w:spacing w:after="60"/>'))
    out.append('<w:style w:type="character" w:styleId="Hyperlink"><w:name w:val="Hyperlink"/><w:uiPriority w:val="99"/>'
               '<w:unhideWhenUsed/><w:rPr><w:color w:val="0563C1"/><w:u w:val="single"/></w:rPr></w:style>')
    borders = "".join('<w:%s w:val="single" w:sz="4" w:space="0" w:color="A6A6A6"/>' % side
                      for side in ("top", "left", "bottom", "right", "insideH", "insideV"))
    out.append('<w:style w:type="table" w:default="1" w:styleId="TableNormal"><w:name w:val="Normal Table"/>'
               '<w:tblPr><w:tblInd w:w="0" w:type="dxa"/><w:tblCellMar><w:top w:w="0" w:type="dxa"/>'
               '<w:left w:w="108" w:type="dxa"/><w:bottom w:w="0" w:type="dxa"/><w:right w:w="108" w:type="dxa"/>'
               '</w:tblCellMar></w:tblPr></w:style>')
    out.append('<w:style w:type="table" w:styleId="TableGrid"><w:name w:val="Table Grid"/><w:basedOn w:val="TableNormal"/>'
               '<w:pPr><w:spacing w:after="0" w:line="240" w:lineRule="auto"/></w:pPr>'
               '<w:tblPr><w:tblBorders>%s</w:tblBorders></w:tblPr></w:style>' % borders)
    out.append("</w:styles>")
    return "".join(out)


def docx_numbering(numbered_lists):
    """One bullet list, plus a list of its own for every numbered run so that each starts again at 1."""
    out = [XML_HEAD, '<w:numbering xmlns:w="%s">' % NS_W]
    for abstract, ordered in ((0, False), (1, True)):
        out.append('<w:abstractNum w:abstractNumId="%d"><w:multiLevelType w:val="hybridMultilevel"/>' % abstract)
        for level in range(9):
            if ordered:
                fmt = ("decimal", "lowerLetter", "lowerRoman")[level % 3]
                text = "%%%d." % (level + 1)
            else:
                fmt, text = "bullet", ("\u2022", "\u25e6", "\u25aa")[level % 3]
            out.append('<w:lvl w:ilvl="%d"><w:start w:val="1"/><w:numFmt w:val="%s"/>%s<w:lvlText w:val="%s"/>'
                       '<w:lvlJc w:val="left"/><w:pPr><w:ind w:left="%d" w:hanging="360"/></w:pPr></w:lvl>'
                       % (level, fmt, '<w:pStyle w:val="ListBullet"/>' if not ordered and level == 0 else "",
                          text, 720 * (level + 1)))
        out.append("</w:abstractNum>")
    out.append('<w:num w:numId="%d"><w:abstractNumId w:val="0"/></w:num>' % BULLET_NUM)
    for n in range(numbered_lists):
        restarts = "".join('<w:lvlOverride w:ilvl="%d"><w:startOverride w:val="1"/></w:lvlOverride>' % i for i in range(9))
        out.append('<w:num w:numId="%d"><w:abstractNumId w:val="1"/>%s</w:num>' % (BULLET_NUM + 1 + n, restarts))
    out.append("</w:numbering>")
    return "".join(out)


class Docx:
    def __init__(self):
        self.body = []
        self.rels = [("rId1", "styles", "styles.xml", False), ("rId2", "numbering", "numbering.xml", False),
                     ("rId3", "settings", "settings.xml", False)]
        self.media = {}
        self.pictures = {}        # source path -> (rId, extension, width, height)
        self.links = {}
        self.drawings = 0
        self.numbered = 0
        self.in_numbered = False

    def rel(self, kind, target, external=False):
        rid = "rId%d" % (len(self.rels) + 1)
        self.rels.append((rid, kind, target, external))
        return rid

    def link(self, url):
        """Word refuses to open a file whose link target isn't a proper URI."""
        url = FORBIDDEN.sub("", str(url)).strip()
        if not re.match(r"(https?|mailto|ftp|file|tel):", url, re.I):
            return None
        url = urllib.parse.quote(url, safe=":/?#[]@!$&'()*+,;=%-._~")
        url = re.sub(r"%(?![0-9A-Fa-f]{2})", "%25", url)
        head, mark, tail = url.partition("#")
        url = head + mark + tail.replace("#", "%23")
        if url not in self.links:
            self.links[url] = self.rel("hyperlink", url, True)
        return self.links[url]

    def runs(self, runs):
        out = []
        for run in runs or []:
            text = str(run.get("text", "")).replace("\r\n", "\n")
            if not text:
                continue
            rid = self.link(run["link"]) if run.get("link") else None
            props = ""
            if rid:
                props += '<w:rStyle w:val="Hyperlink"/>'
            if run.get("bold"):
                props += "<w:b/><w:bCs/>"
            if run.get("italic"):
                props += "<w:i/><w:iCs/>"
            if run.get("underline") and not rid:
                props += '<w:u w:val="single"/>'
            xml = "<w:r>" + ("<w:rPr>%s</w:rPr>" % props if props else "")
            for piece in re.split("([\t\n\r\x0b\u2028\u2029])", text):
                if piece == "\t":
                    xml += "<w:tab/>"
                elif piece in ("\n", "\r", "\x0b", "\u2028", "\u2029"):
                    xml += "<w:br/>"
                elif piece:
                    xml += '<w:t xml:space="preserve">%s</w:t>' % esc(piece)
            xml += "</w:r>"
            out.append('<w:hyperlink r:id="%s" w:history="1">%s</w:hyperlink>' % (rid, xml) if rid else xml)
        return "".join(out)

    def paragraph(self, runs, style=None, numbering=None, align=None):
        props = '<w:pStyle w:val="%s"/>' % style if style else ""
        if numbering:
            props += '<w:numPr><w:ilvl w:val="%d"/><w:numId w:val="%d"/></w:numPr>' % numbering
        if align in ("center", "right"):
            props += '<w:jc w:val="%s"/>' % align
        return "<w:p>%s%s</w:p>" % ("<w:pPr>%s</w:pPr>" % props if props else "", self.runs(runs))

    def image(self, block):
        path = block.get("path", "")
        try:
            if path not in self.pictures:
                ext, px, py = picture_info(path)
                name = "image%d.%s" % (len(self.media) + 1, ext)
                self.media["word/media/" + name] = path
                self.pictures[path] = (self.rel("image", "media/" + name), px, py)
        except (OSError, ValueError, struct.error) as e:
            print("skipped a picture:", e, file=sys.stderr)
            return
        rid, px, py = self.pictures[path]
        width = float(block.get("width_pt") or px * 0.75)
        height = float(block.get("height_pt") or py * 0.75)
        if width <= 0 or height <= 0:
            width, height = px * 0.75 or 1, py * 0.75 or 1
        scale = min(1.0, TEXT_W_PT / width, (TEXT_H_PT - 24) / height)
        cx, cy = max(1, round(width * scale * EMU_PER_PT)), max(1, round(height * scale * EMU_PER_PT))
        self.drawings += 1
        n, alt = self.drawings, esc(block.get("alt", ""))
        self.body.append(
            '<w:p><w:pPr><w:jc w:val="center"/></w:pPr><w:r><w:drawing>'
            '<wp:inline distT="0" distB="0" distL="0" distR="0"><wp:extent cx="%d" cy="%d"/>'
            '<wp:docPr id="%d" name="Picture %d" descr="%s"/>'
            '<wp:cNvGraphicFramePr><a:graphicFrameLocks noChangeAspect="1"/></wp:cNvGraphicFramePr>'
            '<a:graphic><a:graphicData uri="%s"><pic:pic>'
            '<pic:nvPicPr><pic:cNvPr id="%d" name="Picture %d"/><pic:cNvPicPr/></pic:nvPicPr>'
            '<pic:blipFill><a:blip r:embed="%s"/><a:stretch><a:fillRect/></a:stretch></pic:blipFill>'
            '<pic:spPr><a:xfrm><a:off x="0" y="0"/><a:ext cx="%d" cy="%d"/></a:xfrm>'
            '<a:prstGeom prst="rect"><a:avLst/></a:prstGeom></pic:spPr>'
            '</pic:pic></a:graphicData></a:graphic></wp:inline></w:drawing></w:r></w:p>'
            % (cx, cy, n, n, alt, NS_PIC, n, n, rid, cx, cy))

    def table(self, block):
        rows = [row for row in block.get("rows", []) if row]
        if not rows:
            return
        columns = max(len(row) for row in rows)
        width = TEXT_W // columns
        xml = ['<w:tbl><w:tblPr><w:tblStyle w:val="TableGrid"/><w:tblW w:w="%d" w:type="dxa"/>'
               '<w:tblLayout w:type="fixed"/><w:tblLook w:val="04A0" w:firstRow="1" w:lastRow="0" w:firstColumn="0" '
               'w:lastColumn="0" w:noHBand="0" w:noVBand="1"/></w:tblPr><w:tblGrid>' % (width * columns),
               '<w:gridCol w:w="%d"/>' % width * columns, "</w:tblGrid>"]
        for r, row in enumerate(rows):
            header = r == 0 and block.get("header")
            xml.append("<w:tr>" + ("<w:trPr><w:tblHeader/></w:trPr>" if header else ""))
            for c in range(columns):
                runs = row[c] if c < len(row) else []
                if header:
                    runs = [dict(run, bold=True) for run in runs]
                xml.append('<w:tc><w:tcPr><w:tcW w:w="%d" w:type="dxa"/>%s</w:tcPr>%s</w:tc>'
                           % (width, '<w:shd w:val="clear" w:color="auto" w:fill="E7E6E6"/>' if header else "",
                              self.paragraph(runs)))
            xml.append("</w:tr>")
        xml.append("</w:tbl>")
        # a paragraph after every table: Word would otherwise glue two tables into one
        self.body.append("".join(xml) + "<w:p/>")

    def add(self, block):
        kind = block.get("type")
        ordered = kind == "bullet" and bool(block.get("ordered"))
        level = max(0, min(8, int(block.get("level") or 0)))
        # a numbered list carries on through its own deeper bullets
        if not ordered and not (kind == "bullet" and level > 0):
            self.in_numbered = False
        if kind == "heading":
            heading = max(1, min(3, int(block.get("level") or 1)))
            self.body.append(self.paragraph(block.get("runs"), "Heading%d" % heading, align=block.get("align")))
        elif kind == "paragraph":
            self.body.append(self.paragraph(block.get("runs"), align=block.get("align")))
        elif ordered:
            if not self.in_numbered:
                self.numbered += 1
                self.in_numbered = True
            self.body.append(self.paragraph(block.get("runs"), "ListNumber", (level, BULLET_NUM + self.numbered)))
        elif kind == "bullet":
            self.body.append(self.paragraph(block.get("runs"), "ListBullet", (level, BULLET_NUM)))
        elif kind == "table":
            self.table(block)
        elif kind == "image":
            self.image(block)
        elif kind == "pagebreak":
            self.body.append('<w:p><w:r><w:br w:type="page"/></w:r></w:p>')

    def write(self, out, title):
        document = (XML_HEAD + '<w:document xmlns:w="%s" xmlns:r="%s" xmlns:wp="%s" xmlns:a="%s" xmlns:pic="%s"><w:body>'
                    % (NS_W, NS_R, NS_WP, NS_A, NS_PIC)
                    + ("".join(self.body) or "<w:p/>")
                    + '<w:sectPr><w:pgSz w:w="%d" w:h="%d"/><w:pgMar w:top="%d" w:right="%d" w:bottom="%d" w:left="%d" '
                      'w:header="567" w:footer="567" w:gutter="0"/><w:cols w:space="708"/></w:sectPr></w:body></w:document>'
                    % (PAGE_W, PAGE_H, MARGIN, MARGIN, MARGIN, MARGIN))
        settings = (XML_HEAD + '<w:settings xmlns:w="%s"><w:defaultTabStop w:val="720"/>'
                    '<w:characterSpacingControl w:val="doNotCompress"/><w:compat><w:compatSetting w:name="compatibilityMode" '
                    'w:uri="http://schemas.microsoft.com/office/word" w:val="15"/></w:compat></w:settings>' % NS_W)
        word = MIME + "wordprocessingml."
        parts = {
            "[Content_Types].xml": content_types(
                [("word/document.xml", word + "document.main+xml"), ("word/styles.xml", word + "styles+xml"),
                 ("word/numbering.xml", word + "numbering+xml"), ("word/settings.xml", word + "settings+xml")]
                + DOC_PROPS_TYPES),
            "_rels/.rels": package_rels("word/document.xml"),
            "word/document.xml": document,
            "word/styles.xml": docx_styles(),
            "word/numbering.xml": docx_numbering(self.numbered),
            "word/settings.xml": settings,
            "word/_rels/document.xml.rels": relationships(self.rels),
        }
        parts.update(doc_props(title))
        write_package(out, parts, self.media)


def build_docx(spec, out):
    doc = Docx()
    for block in spec.get("blocks", []):
        try:
            doc.add(block)
        except Exception:
            traceback.print_exc()      # one bad block never loses the file
    doc.write(out, spec.get("title", ""))
    return {"blocks": len(spec.get("blocks", []))}


# -- PowerPoint -------------------------------------------------------------------------------------

P_HEAD = XML_HEAD + '<p:%s xmlns:a="' + NS_A + '" xmlns:r="' + NS_R + '" xmlns:p="' + NS_P + '"%s>'
EMPTY_TREE = ('<p:spTree><p:nvGrpSpPr><p:cNvPr id="1" name=""/><p:cNvGrpSpPr/><p:nvPr/></p:nvGrpSpPr>'
              '<p:grpSpPr/>%s</p:spTree>')


def theme():
    colors = (("dk1", "000000"), ("lt1", "FFFFFF"), ("dk2", "1F3864"), ("lt2", "E7E6E6"), ("accent1", "4472C4"),
              ("accent2", "ED7D31"), ("accent3", "A5A5A5"), ("accent4", "FFC000"), ("accent5", "5B9BD5"),
              ("accent6", "70AD47"), ("hlink", "0563C1"), ("folHlink", "954F72"))
    fonts = '<a:latin typeface="Calibri"/><a:ea typeface=""/><a:cs typeface=""/>'
    fill = '<a:solidFill><a:schemeClr val="phClr"/></a:solidFill>'
    line = '<a:ln w="%d">' + fill + "</a:ln>"
    effect = "<a:effectStyle><a:effectLst/></a:effectStyle>"
    return (XML_HEAD + '<a:theme xmlns:a="%s" name="Office Theme"><a:themeElements><a:clrScheme name="Office">' % NS_A
            + "".join('<a:%s><a:srgbClr val="%s"/></a:%s>' % (n, v, n) for n, v in colors)
            + '</a:clrScheme><a:fontScheme name="Office"><a:majorFont>%s</a:majorFont><a:minorFont>%s</a:minorFont>'
              "</a:fontScheme>" % (fonts, fonts)
            + '<a:fmtScheme name="Office"><a:fillStyleLst>%s</a:fillStyleLst><a:lnStyleLst>%s</a:lnStyleLst>'
              "<a:effectStyleLst>%s</a:effectStyleLst><a:bgFillStyleLst>%s</a:bgFillStyleLst></a:fmtScheme>"
            % (fill * 3, "".join(line % w for w in (6350, 12700, 19050)), effect * 3, fill * 3)
            + "</a:themeElements></a:theme>")


def slide_size(points):
    """PowerPoint only accepts slides from 1 to 56 inches."""
    return max(914400, min(51206400, round(float(points) * EMU_PER_PT)))


def build_pptx(spec, out):
    slides = spec.get("slides", [])
    if not slides:
        raise RuntimeError("There is nothing to put on a slide.")
    width = slide_size(spec.get("width_pt") or 960)
    height = slide_size(spec.get("height_pt") or 540)
    pml = MIME + "presentationml."
    parts, media, seen = {}, {}, {}
    overrides = [("ppt/presentation.xml", pml + "presentation.main+xml"),
                 ("ppt/slideMasters/slideMaster1.xml", pml + "slideMaster+xml"),
                 ("ppt/slideLayouts/slideLayout1.xml", pml + "slideLayout+xml"),
                 ("ppt/theme/theme1.xml", MIME + "theme+xml"),
                 ("ppt/presProps.xml", pml + "presProps+xml"),
                 ("ppt/viewProps.xml", pml + "viewProps+xml"),
                 ("ppt/tableStyles.xml", pml + "tableStyles+xml")]
    pres_rels = [("rId1", "slideMaster", "slideMasters/slideMaster1.xml", False),
                 ("rId2", "theme", "theme/theme1.xml", False),
                 ("rId3", "presProps", "presProps.xml", False),
                 ("rId4", "viewProps", "viewProps.xml", False),
                 ("rId5", "tableStyles", "tableStyles.xml", False)]
    slide_ids = []
    for number, slide in enumerate(slides, 1):
        source = slide.get("image", "")
        try:
            if source not in seen:
                ext, px, py = picture_info(source)
                name = "image%d.%s" % (len(media) + 1, ext)
                media["ppt/media/" + name] = source
                seen[source] = (name, px, py)
        except (OSError, ValueError, struct.error) as e:
            print(e, file=sys.stderr)
            raise RuntimeError("The picture for slide %d couldn’t be read." % number)
        name, px, py = seen[source]
        w = float(slide.get("width_pt") or px)
        h = float(slide.get("height_pt") or py)
        if w <= 0 or h <= 0:
            w, h = px or 1, py or 1
        scale = min(width / w, height / h)          # as large as fits: centred, never cropped
        cx, cy = max(1, round(w * scale)), max(1, round(h * scale))
        picture = ('<p:pic><p:nvPicPr><p:cNvPr id="2" name="Picture 1" descr="%s"/>'
                   '<p:cNvPicPr><a:picLocks noChangeAspect="1"/></p:cNvPicPr><p:nvPr/></p:nvPicPr>'
                   '<p:blipFill><a:blip r:embed="rId2"/><a:stretch><a:fillRect/></a:stretch></p:blipFill>'
                   '<p:spPr><a:xfrm><a:off x="%d" y="%d"/><a:ext cx="%d" cy="%d"/></a:xfrm>'
                   '<a:prstGeom prst="rect"><a:avLst/></a:prstGeom></p:spPr></p:pic>'
                   % (esc(slide.get("alt", "")), (width - cx) // 2, (height - cy) // 2, cx, cy))
        parts["ppt/slides/slide%d.xml" % number] = (
            P_HEAD % ("sld", "") + "<p:cSld>" + EMPTY_TREE % picture + "</p:cSld>"
            "<p:clrMapOvr><a:masterClrMapping/></p:clrMapOvr></p:sld>")
        parts["ppt/slides/_rels/slide%d.xml.rels" % number] = relationships(
            [("rId1", "slideLayout", "../slideLayouts/slideLayout1.xml", False),
             ("rId2", "image", "../media/" + name, False)])
        overrides.append(("ppt/slides/slide%d.xml" % number, pml + "slide+xml"))
        rid = "rId%d" % (len(pres_rels) + 1)
        pres_rels.append((rid, "slide", "slides/slide%d.xml" % number, False))
        slide_ids.append('<p:sldId id="%d" r:id="%s"/>' % (255 + number, rid))

    parts["ppt/presentation.xml"] = (
        P_HEAD % ("presentation", "")
        + '<p:sldMasterIdLst><p:sldMasterId id="2147483648" r:id="rId1"/></p:sldMasterIdLst>'
        + "<p:sldIdLst>%s</p:sldIdLst>" % "".join(slide_ids)
        + '<p:sldSz cx="%d" cy="%d"/><p:notesSz cx="6858000" cy="9144000"/></p:presentation>' % (width, height))
    parts["ppt/_rels/presentation.xml.rels"] = relationships(pres_rels)
    parts["ppt/slideMasters/slideMaster1.xml"] = (
        P_HEAD % ("sldMaster", "")
        + '<p:cSld><p:bg><p:bgRef idx="1001"><a:schemeClr val="bg1"/></p:bgRef></p:bg>' + EMPTY_TREE % "" + "</p:cSld>"
        '<p:clrMap bg1="lt1" tx1="dk1" bg2="lt2" tx2="dk2" accent1="accent1" accent2="accent2" accent3="accent3" '
        'accent4="accent4" accent5="accent5" accent6="accent6" hlink="hlink" folHlink="folHlink"/>'
        '<p:sldLayoutIdLst><p:sldLayoutId id="2147483649" r:id="rId1"/></p:sldLayoutIdLst></p:sldMaster>')
    parts["ppt/slideMasters/_rels/slideMaster1.xml.rels"] = relationships(
        [("rId1", "slideLayout", "../slideLayouts/slideLayout1.xml", False),
         ("rId2", "theme", "../theme/theme1.xml", False)])
    parts["ppt/slideLayouts/slideLayout1.xml"] = (
        P_HEAD % ("sldLayout", ' type="blank" preserve="1"')
        + '<p:cSld name="Blank">' + EMPTY_TREE % "" + "</p:cSld>"
        "<p:clrMapOvr><a:masterClrMapping/></p:clrMapOvr></p:sldLayout>")
    parts["ppt/slideLayouts/_rels/slideLayout1.xml.rels"] = relationships(
        [("rId1", "slideMaster", "../slideMasters/slideMaster1.xml", False)])
    parts["ppt/theme/theme1.xml"] = theme()
    parts["ppt/presProps.xml"] = P_HEAD % ("presentationPr", "") + "</p:presentationPr>"
    parts["ppt/viewProps.xml"] = P_HEAD % ("viewPr", "") + "</p:viewPr>"
    parts["ppt/tableStyles.xml"] = (XML_HEAD + '<a:tblStyleLst xmlns:a="%s" def="{5C22544A-7EE6-4342-B048-85BDC9FD1C3A}"/>' % NS_A)
    parts["_rels/.rels"] = package_rels("ppt/presentation.xml")
    parts.update(doc_props(spec.get("title", "")))
    parts["[Content_Types].xml"] = content_types(overrides + DOC_PROPS_TYPES)
    write_package(out, parts, media)
    return {"slides": len(slides)}


def main():
    builders = {"build-docx": build_docx, "build-pptx": build_pptx}
    if len(sys.argv) != 4 or sys.argv[1] not in builders:
        print(__doc__, file=sys.stderr)
        print(json.dumps({"ok": False, "error": "Wrong arguments."}))
        return 2
    try:
        with open(sys.argv[2], encoding="utf-8") as f:
            spec = json.load(f)
        result = builders[sys.argv[1]](spec, sys.argv[3])
    except RuntimeError as e:
        print(json.dumps({"ok": False, "error": str(e)}, ensure_ascii=False))
        return 1
    except Exception:
        traceback.print_exc()
        kind = "Word" if sys.argv[1] == "build-docx" else "PowerPoint"
        print(json.dumps({"ok": False, "error": "Couldn’t write the %s file." % kind}, ensure_ascii=False))
        return 1
    print(json.dumps(dict({"ok": True}, **result)))
    return 0


if __name__ == "__main__":
    sys.exit(main())
