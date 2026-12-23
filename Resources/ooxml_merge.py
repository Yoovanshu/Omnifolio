#!/usr/bin/env python3
"""Lossless merger for .docx and .pptx packages (stdlib only).

    ooxml_merge.py docx OUT IN...
    ooxml_merge.py pptx OUT IN...

The last line printed is JSON: {"ok":true} or {"ok":false,"error":"..."}.

The first file is the base. Later files are moved into it part by part, renaming
whatever would collide, so that each one keeps its own look.
"""
import copy
import json
import os
import posixpath
import random
import re
import sys
import tempfile
import traceback
import zipfile
import zlib
from urllib.parse import unquote
from xml.dom import Node, minidom

ELEMENT = Node.ELEMENT_NODE

REL_NS = "http://schemas.openxmlformats.org/officeDocument/2006/relationships"
# The code matches tags by prefix, so files using other prefixes are normalised.
PREFIXES = {
    "http://schemas.openxmlformats.org/wordprocessingml/2006/main": "w",
    "http://schemas.openxmlformats.org/presentationml/2006/main": "p",
    "http://schemas.openxmlformats.org/drawingml/2006/main": "a",
    "http://schemas.openxmlformats.org/drawingml/2006/chart": "c",
    "http://schemas.openxmlformats.org/drawingml/2006/wordprocessingDrawing": "wp",
    "http://schemas.microsoft.com/office/word/2010/wordml": "w14",
    REL_NS: "r",
}


class Friendly(Exception):
    pass


# ---------------------------------------------------------------- XML helpers

def parse_xml(data):
    dom = minidom.parseString(data)
    normalise_prefixes(dom.documentElement)
    return dom


def normalise_prefixes(root):
    renames = {}
    for name, value in list(root.attributes.items()):
        if name == "xmlns" or name.startswith("xmlns:"):
            prefix = name[6:]
            want = PREFIXES.get(value)
            if want and want != prefix and not root.hasAttribute("xmlns:" + want):
                renames[prefix] = want
    if not renames:
        return

    def renamed(name, is_attribute):
        prefix, _, local = name.rpartition(":")
        if is_attribute and not prefix:
            return name
        return renames[prefix] + ":" + local if prefix in renames else name

    for el in walk(root):
        el.tagName = el.nodeName = renamed(el.tagName, False)
        for name, value in list(el.attributes.items()):
            if not name.startswith("xmlns") and renamed(name, True) != name:
                el.removeAttribute(name)
                el.setAttribute(renamed(name, True), value)
    for old, new in renames.items():
        attr = "xmlns:" + old if old else "xmlns"
        uri = root.getAttribute(attr)
        root.removeAttribute(attr)
        root.setAttribute("xmlns:" + new, uri)


def _escape_text(s):
    return s.replace("&", "&amp;").replace("<", "&lt;").replace(">", "&gt;").replace("\r", "&#13;")


def _escape_attr(s):
    # Newlines and tabs must be entities or a reader turns them into spaces.
    return (_escape_text(s).replace('"', "&quot;").replace("\n", "&#10;").replace("\t", "&#9;"))


def serialise(dom):
    out = ['<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\r\n']
    write = out.append
    stack = [dom.documentElement]
    while stack:
        node = stack.pop()
        if isinstance(node, str):
            write(node)
            continue
        if node.nodeType == ELEMENT:
            write("<" + node.tagName)
            attrs = node._attrs
            if attrs:
                for name, attr in attrs.items():
                    write(' %s="%s"' % (name, _escape_attr(attr.value)))
            if node.childNodes:
                write(">")
                stack.append("</%s>" % node.tagName)
                stack.extend(reversed(node.childNodes))
            else:
                write("/>")
        elif node.nodeType in (Node.TEXT_NODE, Node.CDATA_SECTION_NODE):
            write(_escape_text(node.data))
    return "".join(out).encode("utf-8")


def walk(el):
    """The element and all its descendants, in document order."""
    stack = [el]
    while stack:
        node = stack.pop()
        yield node
        stack.extend([c for c in reversed(node.childNodes) if c.nodeType == ELEMENT])


def find_all(el, *names):
    return [e for e in walk(el) if e.tagName in names]


def kids(el, name=None):
    return [c for c in el.childNodes if c.nodeType == ELEMENT and (name is None or c.tagName == name)]


def kid(el, name):
    if el is None:
        return None
    for c in el.childNodes:
        if c.nodeType == ELEMENT and c.tagName == name:
            return c
    return None


def path_to(el, *names):
    for name in names:
        el = kid(el, name)
    return el


def val(el, *names):
    found = path_to(el, *names)
    return found.getAttribute("w:val") if found is not None else ""


def make(dom, tag, **attrs):
    el = dom.createElement(tag)
    for name, value in attrs.items():
        el.setAttribute(name.replace("_", ":", 1), str(value))
    return el


def set_rid(el, rid):
    # minidom treats a new unprefixed "id" and "r:id" as one attribute unless
    # the latter carries its namespace.
    el.setAttributeNS(REL_NS, "r:id", rid)


def remove(el):
    if el.parentNode is not None:
        el.parentNode.removeChild(el)


def insert_ordered(parent, child, order):
    """Insert child where the schema wants it among parent's children."""
    rank = order.index(child.tagName) if child.tagName in order else len(order)
    for existing in kids(parent):
        other = order.index(existing.tagName) if existing.tagName in order else len(order)
        if other > rank:
            parent.insertBefore(child, existing)
            return child
    parent.appendChild(child)
    return child


def ensure(parent, tag, order):
    found = kid(parent, tag)
    if found is None:
        found = insert_ordered(parent, parent.ownerDocument.createElement(tag), order)
    return found


def adopt_namespaces(target_dom, source_dom, moved):
    """Make prefixes used by nodes moved between documents stay declared."""
    target, source = target_dom.documentElement, source_dom.documentElement
    for name, value in source.attributes.items():
        if not name.startswith("xmlns"):
            continue
        if not target.hasAttribute(name):
            target.setAttribute(name, value)
        elif target.getAttribute(name) != value:
            for node in moved:
                if not node.hasAttribute(name):
                    node.setAttribute(name, value)
    ignorable = source.getAttribute("mc:Ignorable").split()
    if ignorable:
        have = target.getAttribute("mc:Ignorable").split()
        merged = have + [p for p in ignorable if p not in have and target.hasAttribute("xmlns:" + p)]
        if merged:
            if not target.hasAttribute("xmlns:mc"):
                target.setAttribute("xmlns:mc", "http://schemas.openxmlformats.org/markup-compatibility/2006")
            target.setAttribute("mc:Ignorable", " ".join(merged))


# ---------------------------------------------------------------- packages

class Rel:
    def __init__(self, rid, rtype, target, external=False):
        self.id, self.type, self.target, self.external = rid, rtype, target, external

    @property
    def kind(self):
        return self.type.rsplit("/", 1)[-1]


class Part:
    def __init__(self, name, ctype, data=None, source=None):
        self.name, self.ctype = name, ctype
        self.source = source          # (Package, ZipInfo) while untouched
        self._data = data
        self._dom = None
        self.rels = []

    @property
    def data(self):
        if self._data is None:
            package, info = self.source
            self._data = package.zip.read(info)
        return self._data

    @property
    def dom(self):
        if self._dom is None:
            self._dom = parse_xml(self.data)
        return self._dom

    @property
    def root(self):
        return self.dom.documentElement

    def set_xml(self, data):
        self._data, self._dom, self.source = data, None, None

    def is_xml(self):
        return self.ctype.endswith("xml") or self.name.endswith(".xml")

    def rel(self, rid):
        return next((r for r in self.rels if r.id == rid), None)

    def rels_of(self, kind):
        return [r for r in self.rels if r.kind == kind]

    def add_rel(self, rtype, target, external=False):
        for r in self.rels:
            if r.type == rtype and r.target == target and r.external == external:
                return r.id
        used = {r.id for r in self.rels}
        n = len(self.rels) + 1
        while "rId%d" % n in used:
            n += 1
        self.rels.append(Rel("rId%d" % n, rtype, target, external))
        return "rId%d" % n


class Package:
    def __init__(self, path):
        self.path = path
        self.label = os.path.basename(path)
        self.parts = {}
        self.defaults = {}
        self.root_rels = []
        self._names = set()
        self._media = None
        try:
            self.zip = zipfile.ZipFile(path)
            self._read()
        except Friendly:
            raise
        except Exception as error:       # zip, XML and structure errors alike
            traceback.print_exc()
            raise Friendly("\u201c%s\u201d could not be read. It may be damaged, password-protected, "
                           "or not really a Word or PowerPoint file." % self.label) from error

    def _read(self):
        infos = {i.filename: i for i in self.zip.infolist() if not i.filename.endswith("/")}
        types = minidom.parseString(self.zip.read(infos["[Content_Types].xml"])).documentElement
        overrides = {}
        for el in kids(types):
            if el.localName == "Default" or el.tagName.endswith("Default"):
                self.defaults[el.getAttribute("Extension").lower()] = el.getAttribute("ContentType")
            else:
                overrides[el.getAttribute("PartName").lstrip("/").lower()] = el.getAttribute("ContentType")
        lower = {n.lower(): n for n in infos}
        rels_files = {}
        for name, info in infos.items():
            if name == "[Content_Types].xml":
                continue
            if name.endswith(".rels") and "_rels/" in name:
                folder, base = name.rsplit("_rels/", 1)
                rels_files[folder + base[:-5]] = info
                continue
            ext = posixpath.splitext(name)[1][1:].lower()
            ctype = overrides.get(name.lower(), self.defaults.get(ext, "application/octet-stream"))
            self.parts[name] = Part(name, ctype, source=(self, info))
        for owner, info in rels_files.items():
            rels = self._parse_rels(self.zip.read(info), posixpath.dirname(owner), lower)
            if owner == "":
                self.root_rels = rels
            elif owner in self.parts:
                self.parts[owner].rels = rels
        self._names = {n.lower() for n in self.parts}

    def _parse_rels(self, data, folder, lower):
        rels = []
        for el in kids(minidom.parseString(data).documentElement):
            target = el.getAttribute("Target")
            external = el.getAttribute("TargetMode") == "External"
            if not external:
                path = target.lstrip("/") if target.startswith("/") else posixpath.normpath(posixpath.join(folder, target))
                path = lower.get(path.lower()) or lower.get(unquote(path).lower())
                if path is None:        # a dangling link ("../NULL"): leave it out
                    continue
                target = path
            rels.append(Rel(el.getAttribute("Id"), el.getAttribute("Type"), target, external))
        return rels

    @property
    def main(self):
        for r in self.root_rels:
            if r.kind == "officeDocument":
                return self.parts[r.target]
        raise Friendly("\u201c%s\u201d is not a Word or PowerPoint file." % self.label)

    def related(self, part, kind):
        for r in part.rels:
            if r.kind == kind and not r.external:
                return self.parts.get(r.target)
        return None

    # -- adding parts

    def free_name(self, wanted):
        if wanted.lower() not in self._names:
            self._names.add(wanted.lower())
            return wanted
        folder, base = posixpath.split(wanted)
        stem, ext = posixpath.splitext(base)
        stem = stem.rstrip("0123456789") or "part"
        n = 1
        while True:
            name = posixpath.join(folder, "%s%d%s" % (stem, n, ext))
            if name.lower() not in self._names:
                self._names.add(name.lower())
                return name
            n += 1

    def new_part(self, wanted, ctype, data):
        part = Part(self.free_name(wanted), ctype, data=data)
        self.parts[part.name] = part
        return part

    def clone(self, part, name=None):
        """A copy of a part from another package (relationships not included)."""
        name = name or self.free_name(part.name)
        if part._dom is not None:
            new = Part(name, part.ctype, data=serialise(part._dom))
        else:
            new = Part(name, part.ctype, data=part._data, source=part.source)
        self.parts[name] = new
        return new

    def media(self, part):
        """Pictures, audio and video are shared when byte-identical."""
        if self._media is None:
            self._media = {}
            for p in list(self.parts.values()):
                if "/media/" in p.name:
                    self._media.setdefault(digest(p), p.name)
        key = digest(part)
        if key not in self._media:
            self._media[key] = self.clone(part).name
        return self._media[key]

    # -- saving

    def reachable(self):
        seen, queue = [], [r.target for r in self.root_rels if not r.external]
        found = set(queue)
        while queue:
            name = queue.pop(0)
            part = self.parts.get(name)
            if part is None:
                continue
            seen.append(part)
            for r in part.rels:
                if not r.external and r.target not in found:
                    found.add(r.target)
                    queue.append(r.target)
        return seen

    def save(self, out):
        parts = self.reachable()
        folder = os.path.dirname(os.path.abspath(out))
        handle, temp = tempfile.mkstemp(suffix=".part", dir=folder)
        os.close(handle)
        try:
            with zipfile.ZipFile(temp, "w", zipfile.ZIP_DEFLATED, compresslevel=5) as z:
                z.writestr("[Content_Types].xml", self._content_types(parts))
                z.writestr("_rels/.rels", rels_xml("", self.root_rels))
                for part in parts:
                    if part._dom is not None:
                        z.writestr(part.name, serialise(part._dom))
                    elif part.source is not None:
                        copy_compressed(z, part)
                    else:
                        z.writestr(part.name, part.data)
                    if part.rels:
                        folder_, base = posixpath.split(part.name)
                        z.writestr(posixpath.join(folder_, "_rels", base + ".rels"),
                                   rels_xml(folder_, part.rels))
            umask = os.umask(0)
            os.umask(umask)
            os.chmod(temp, 0o666 & ~umask)
            os.replace(temp, out)
        finally:
            if os.path.exists(temp):
                os.remove(temp)

    def _content_types(self, parts):
        defaults = {"rels": "application/vnd.openxmlformats-package.relationships+xml",
                    "xml": "application/xml"}
        overrides = []
        for part in parts:
            # Only a real extension may become a default; "ppt/metadata" (Google Slides) has none.
            ext = posixpath.splitext(part.name)[1][1:].lower()
            if ext and ext != "xml" and ext not in defaults and part.ctype != "application/octet-stream":
                defaults[ext] = part.ctype
            if not ext or defaults.get(ext) != part.ctype:
                overrides.append((part.name, part.ctype))
        xml = ['<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\r\n'
               '<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types">']
        xml += ['<Default Extension="%s" ContentType="%s"/>' % (_escape_attr(e), _escape_attr(t))
                for e, t in defaults.items()]
        xml += ['<Override PartName="/%s" ContentType="%s"/>' % (_escape_attr(n), _escape_attr(t))
                for n, t in overrides]
        xml.append("</Types>")
        return "".join(xml).encode("utf-8")


def digest(part):
    if part._data is None:
        info = part.source[1]
        return (info.file_size, info.CRC)
    return (len(part.data), zlib.crc32(part.data))


def rels_xml(folder, rels):
    xml = ['<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\r\n'
           '<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">']
    for r in rels:
        target = r.target if r.external else posixpath.relpath("/" + r.target, "/" + folder)
        mode = ' TargetMode="External"' if r.external else ""
        xml.append('<Relationship Id="%s" Type="%s" Target="%s"%s/>'
                   % (_escape_attr(r.id), _escape_attr(r.type), _escape_attr(target), mode))
    xml.append("</Relationships>")
    return "".join(xml).encode("utf-8")


def copy_compressed(z, part):
    """Move a part's compressed bytes straight across: no inflate, no deflate."""
    package, info = part.source
    if info.compress_type not in (zipfile.ZIP_STORED, zipfile.ZIP_DEFLATED) or info.flag_bits & 1:
        z.writestr(part.name, part.data)
        return
    with open(package.path, "rb") as f:
        f.seek(info.header_offset)
        header = f.read(30)
        f.seek(int.from_bytes(header[26:28], "little") + int.from_bytes(header[28:30], "little"), 1)
        blob = f.read(info.compress_size)
    new = zipfile.ZipInfo(part.name, info.date_time)
    new.compress_type = info.compress_type
    new.CRC, new.compress_size, new.file_size = info.CRC, info.compress_size, info.file_size
    new.external_attr = 0o600 << 16
    new.header_offset = z.fp.tell()
    z.fp.write(new.FileHeader())
    z.fp.write(blob)
    z.filelist.append(new)
    z.NameToInfo[new.filename] = new
    z.start_dir = z.fp.tell()
    z._didModify = True


def copy_tree(source, target, part, memo, skip=lambda part, rel: False, name=None):
    """Copy a part and everything it links to into the target package.

    Relationship ids are kept, so the copied XML needs no editing unless a
    link was skipped; skipped ids are recorded in memo["dropped"].
    """
    if part.name in memo:
        return memo[part.name]
    if "/media/" in part.name:
        memo[part.name] = target.media(part)
        return memo[part.name]
    new = target.clone(part, name)
    memo[part.name] = new.name
    for r in part.rels:
        if skip(part, r):
            memo.setdefault("dropped", {}).setdefault(new.name, set()).add(r.id)
        elif r.external:
            new.rels.append(Rel(r.id, r.type, r.target, True))
        else:
            child = source.parts[r.target]
            new.rels.append(Rel(r.id, r.type, copy_tree(source, target, child, memo, skip)))
    return new.name


def r_attributes(el):
    """(element, attribute name) pairs that hold a relationship id."""
    for node in walk(el):
        for name in list(node._attrs or ()):
            if name.startswith("r:") or name in ("o:relid",):
                yield node, name


def check_supported(package, kind):
    main = package.main
    if "purl.oclc.org/ooxml" in main.data[:4000].decode("utf-8", "replace"):
        raise Friendly("\u201c%s\u201d is saved as Strict Open XML. Open it and save it as a normal .%s first."
                       % (package.label, kind))
    wanted = "wordprocessingml" if kind == "docx" else "presentationml"
    alt = "ms-word" if kind == "docx" else "ms-powerpoint"
    if wanted not in main.ctype and alt not in main.ctype:
        raise Friendly("\u201c%s\u201d is not a %s file."
                       % (package.label, "Word" if kind == "docx" else "PowerPoint"))


def drop_macros(package):
    unwanted = ("vbaProject", "vbaData", "keyMapCustomizations", "attachedToolbars", "vbaProjectSignature")
    for part in package.parts.values():
        part.rels = [r for r in part.rels if r.kind not in unwanted]
    package.root_rels = [r for r in package.root_rels if r.kind not in unwanted]


# ---------------------------------------------------------------- themes

SCHEME_ALIAS = {"tx1": "dk1", "bg1": "lt1", "tx2": "dk2", "bg2": "lt2"}
WORD_COLOUR = {
    "dark1": "dk1", "light1": "lt1", "dark2": "dk2", "light2": "lt2",
    "text1": "dk1", "background1": "lt1", "text2": "dk2", "background2": "lt2",
    "hyperlink": "hlink", "followedHyperlink": "folHlink",
}


class Theme:
    def __init__(self, part):
        self.fonts, self.colours = {}, {}
        if part is None:
            return
        elements = kid(part.root, "a:themeElements")
        for name, hex_el in ((c.tagName.split(":")[1], kids(c)) for c in kids(kid(elements, "a:clrScheme"))):
            if hex_el:
                self.colours[name] = hex_el[0].getAttribute("val" if hex_el[0].tagName == "a:srgbClr" else "lastClr")
        for which in ("major", "minor"):
            group = path_to(elements, "a:fontScheme", "a:%sFont" % which)
            for tag, script in (("a:latin", "Ascii"), ("a:latin", "HAnsi"), ("a:ea", "EastAsia"), ("a:cs", "Bidi")):
                face = kid(group, tag)
                self.fonts[which + script] = face.getAttribute("typeface") if face is not None else ""

    def __eq__(self, other):
        return self.fonts == other.fonts and self.colours == other.colours

    def drawing_font(self, token):
        """'+mn-lt' and friends, as used by DrawingML."""
        match = re.fullmatch(r"\+(mj|mn)-(lt|ea|cs)", token)
        if not match:
            return token
        which = "major" if match.group(1) == "mj" else "minor"
        return self.fonts.get(which + {"lt": "Ascii", "ea": "EastAsia", "cs": "Bidi"}[match.group(2)], "")


FONT_ATTRS = (("w:asciiTheme", "w:ascii"), ("w:hAnsiTheme", "w:hAnsi"),
              ("w:eastAsiaTheme", "w:eastAsia"), ("w:cstheme", "w:cs"))
THEMED = (("w:themeColor", "w:themeTint", "w:themeShade", ("w:val", "w:color")),
          ("w:themeFill", "w:themeFillTint", "w:themeFillShade", ("w:fill",)))


def shade_tint(colour, tint, shade):
    rgb = [int(colour[i:i + 2], 16) for i in (0, 2, 4)]
    if shade:
        rgb = [c * int(shade, 16) / 255 for c in rgb]
    if tint:
        rgb = [255 - (255 - c) * int(tint, 16) / 255 for c in rgb]
    return "".join("%02X" % round(c) for c in rgb)


def literal_word(el, theme):
    """Replace one WordprocessingML element's theme references with values."""
    if el.tagName == "w:rFonts":
        for themed, plain in FONT_ATTRS:
            if el.hasAttribute(themed):
                face = theme.fonts.get(el.getAttribute(themed))
                el.removeAttribute(themed)
                if face:
                    el.setAttribute(plain, face)
        return
    for colour_attr, tint, shade, value_attrs in THEMED:
        if not el.hasAttribute(colour_attr):
            continue
        key = el.getAttribute(colour_attr)
        key = WORD_COLOUR.get(key, key)
        # Word stores the computed colour beside the theme name; prefer that.
        target = "w:fill" if value_attrs == ("w:fill",) else (
            "w:val" if el.tagName == "w:color" else "w:color")
        if key in theme.colours and el.getAttribute(target) in ("", "auto"):
            el.setAttribute(target, shade_tint(theme.colours[key], el.getAttribute(tint), el.getAttribute(shade)))
        for attr in (colour_attr, tint, shade):
            if el.hasAttribute(attr):
                el.removeAttribute(attr)


def literalise(root, theme):
    """Resolve every theme reference under root (Word and DrawingML)."""
    for el in walk(root):
        tag = el.tagName
        if tag.startswith("w:") or tag.startswith("w14:"):
            literal_word(el, theme)
        elif tag == "a:schemeClr":
            key = el.getAttribute("val")
            colour = theme.colours.get(SCHEME_ALIAS.get(key, key))
            if colour:
                el.tagName = el.nodeName = "a:srgbClr"
                el.setAttribute("val", colour)
        elif tag in ("a:latin", "a:ea", "a:cs", "a:sym"):
            face = el.getAttribute("typeface")
            if face.startswith("+"):
                el.setAttribute("typeface", theme.drawing_font(face))


# ================================================================ DOCX

W_NS = "http://schemas.openxmlformats.org/wordprocessingml/2006/main"
OFFICE_REL = "http://schemas.openxmlformats.org/officeDocument/2006/relationships/"
WML = "application/vnd.openxmlformats-officedocument.wordprocessingml."

PPR_ORDER = ["w:" + n for n in (
    "pStyle keepNext keepLines pageBreakBefore framePr widowControl numPr suppressLineNumbers pBdr shd tabs "
    "suppressAutoHyphens kinsoku wordWrap overflowPunct topLinePunct autoSpaceDE autoSpaceDN bidi "
    "adjustRightInd snapToGrid spacing ind contextualSpacing mirrorIndents suppressOverlap jc textDirection "
    "textAlignment textboxTightWrap outlineLvl divId cnfStyle rPr sectPr pPrChange").split()]
RPR_ORDER = ["w:" + n for n in (
    "rStyle rFonts b bCs i iCs caps smallCaps strike dstrike outline shadow emboss imprint noProof snapToGrid "
    "vanish webHidden color spacing w kern position sz szCs highlight u effect bdr shd fitText vertAlign rtl cs "
    "em lang eastAsianLayout specVanish oMath").split()]
STYLE_ORDER = ["w:" + n for n in (
    "name aliases basedOn next link autoRedefine hidden uiPriority semiHidden unhideWhenUsed qFormat locked "
    "personal personalCompose personalReply rsid pPr rPr tblPr trPr tcPr tblStylePr").split()]
SECT_ORDER = ["w:" + n for n in (
    "headerReference footerReference footnotePr endnotePr type pgSz pgMar paperSrc pgBorders lnNumType "
    "pgNumType cols formProt vAlign noEndnote titlePg textDirection bidi rtlGutter docGrid printerSettings "
    "sectPrChange").split()]
NOTE_PR_ORDER = ["w:pos", "w:numFmt", "w:numStart", "w:numRestart", "w:footnote", "w:endnote"]
SETTINGS_ORDER = ["w:" + n for n in (
    "writeProtection view zoom removePersonalInformation removeDateAndTime doNotDisplayPageBoundaries "
    "displayBackgroundShape printPostScriptOverText printFractionalCharacterWidth printFormsData "
    "embedTrueTypeFonts embedSystemFonts saveSubsetFonts saveFormsData mirrorMargins alignBordersAndEdges "
    "bordersDoNotSurroundHeader bordersDoNotSurroundFooter gutterAtTop hideSpellingErrors "
    "hideGrammaticalErrors activeWritingStyle proofState formsDesign attachedTemplate linkStyles "
    "stylePaneFormatFilter stylePaneSortMethod documentType mailMerge revisionView trackRevisions "
    "doNotTrackMoves doNotTrackFormatting documentProtection autoFormatOverride styleLockTheme "
    "styleLockQFSet defaultTabStop autoHyphenation consecutiveHyphenLimit hyphenationZone "
    "doNotHyphenateCaps showEnvelope summaryLength clickAndTypeStyle defaultTableStyle evenAndOddHeaders "
    "bookFoldRevPrinting bookFoldPrinting bookFoldPrintingSheets drawingGridHorizontalSpacing "
    "drawingGridVerticalSpacing displayHorizontalDrawingGridEvery displayVerticalDrawingGridEvery "
    "doNotUseMarginsForDrawingGridOrigin drawingGridHorizontalOrigin drawingGridVerticalOrigin "
    "doNotShadeFormData noPunctuationKerning characterSpacingControl printTwoOnOne "
    "strictFirstAndLastChars noLineBreaksAfter noLineBreaksBefore savePreviewPicture "
    "doNotValidateAgainstSchema saveInvalidXml ignoreMixedContent alwaysShowPlaceholderText "
    "doNotDemarcateInvalidXml saveXmlDataOnly useXSLTWhenSaving saveThroughXslt showXMLTags "
    "alwaysMergeEmptyNamespace updateFields hdrShapeDefaults footnotePr endnotePr compat docVars rsids "
    "mathPr attachedSchema themeFontLang clrSchemeMapping doNotIncludeSubdocsInStats "
    "doNotAutoCompressPictures forceUpgrade captions readModeInkLockDown smartTagType schemaLibrary "
    "shapeDefaults doNotEmbedSmartTags decimalSymbol listSeparator").split()]
SETTINGS_ORDER = ["m:mathPr" if n == "w:mathPr" else n for n in SETTINGS_ORDER]

# Attributes of these elements combine one by one across the style hierarchy.
BY_ATTRIBUTE = {"w:rFonts", "w:spacing", "w:ind", "w:lang"}
# What an unset property means, for when the base's defaults set it and a later file's do not.
NEUTRAL = {
    ("p", "w:spacing", "w:before"): "0", ("p", "w:spacing", "w:after"): "0",
    ("p", "w:spacing", "w:line"): "240", ("p", "w:spacing", "w:lineRule"): "auto",
    ("p", "w:ind", "w:left"): "0", ("p", "w:ind", "w:right"): "0",
    ("p", "w:ind", "w:firstLine"): "0", ("p", "w:ind", "w:start"): "0", ("p", "w:ind", "w:end"): "0",
    ("p", "w:widowControl", "w:val"): "0", ("p", "w:jc", "w:val"): "left",
    ("p", "w:contextualSpacing", "w:val"): "0", ("p", "w:suppressAutoHyphens", "w:val"): "0",
    ("r", "w:sz", "w:val"): "20", ("r", "w:szCs", "w:val"): "20", ("r", "w:kern", "w:val"): "0",
    ("r", "w:rFonts", "w:ascii"): "Times New Roman", ("r", "w:rFonts", "w:hAnsi"): "Times New Roman",
    ("r", "w:rFonts", "w:cs"): "Times New Roman", ("r", "w:color", "w:val"): "auto",
    ("r", "w14:ligatures", "w14:val"): "none", ("r", "w:b", "w:val"): "0", ("r", "w:i", "w:val"): "0",
}
# Properties that are on merely by being present.
TOGGLES = {"w:widowControl", "w:contextualSpacing", "w:suppressAutoHyphens", "w:b", "w:i",
           "w:keepNext", "w:keepLines", "w:caps", "w:smallCaps"}


def props(container, group):
    """Flatten a pPr ('p') or rPr ('r') into {(group, element, attribute): value}."""
    found = {}
    if container is None:
        return found
    for el in kids(container):
        tag = el.tagName
        if tag in ("w:pStyle", "w:rStyle", "w:rPr", "w:sectPr", "w:pPrChange", "w:rPrChange", "w:numPr"):
            continue
        attrs = dict(el.attributes.items())
        if tag in BY_ATTRIBUTE:
            for name, value in attrs.items():
                found[(group, tag, name)] = value
        else:
            if tag in TOGGLES and "w:val" not in attrs:
                attrs["w:val"] = "1"
            if not attrs:
                found[(group, tag, "")] = ""
            for name, value in attrs.items():
                found[(group, tag, name)] = value
    return found


def set_prop(dom, container, key, value):
    group, tag, attr = key
    el = ensure(container, tag, PPR_ORDER if group == "p" else RPR_ORDER)
    if attr:
        el.setAttribute(attr, value)


class Styles:
    def __init__(self, dom, theme):
        self.dom, self.theme = dom, theme
        root = dom.documentElement
        self.by_id = {s.getAttribute("w:styleId"): s for s in kids(root, "w:style")}
        self.names = {val(s, "w:name").lower() for s in self.by_id.values()}
        self.defaults = {}
        for sid, style in self.by_id.items():
            if style.getAttribute("w:default") in ("1", "true", "on"):
                self.defaults[style.getAttribute("w:type") or "paragraph"] = sid
        dd = kid(root, "w:docDefaults")
        self.dd_p = path_to(dd, "w:pPrDefault", "w:pPr")
        self.dd_r = path_to(dd, "w:rPrDefault", "w:rPr")

    def doc_defaults(self):
        holder = make(self.dom, "x")
        for source in (self.dd_p, self.dd_r):
            holder.appendChild(source.cloneNode(True) if source is not None else make(self.dom, "x"))
        literalise(holder, self.theme)
        found = props(holder.childNodes[0], "p")
        found.update(props(holder.childNodes[1], "r"))
        return found

    def chain(self, sid):
        """The style and its ancestors, nearest first."""
        seen = []
        while sid in self.by_id and sid not in seen:
            seen.append(sid)
            sid = val(self.by_id[sid], "w:basedOn")
        return [self.by_id[s] for s in seen]

    def chain_props(self, sid):
        found = {}
        for style in reversed(self.chain(sid)):
            holder = style.cloneNode(True)
            literalise(holder, self.theme)
            found.update(props(kid(holder, "w:pPr"), "p"))
            found.update(props(kid(holder, "w:rPr"), "r"))
        return found

    def num_of(self, sid):
        """(numId, level) the style gets from its chain, if it is a list style."""
        num, level = "", ""
        for style in self.chain(sid):
            num = num or val(style, "w:pPr", "w:numPr", "w:numId")
            level = level or val(style, "w:pPr", "w:numPr", "w:ilvl")
        return (num, level) if num and num != "0" else None

    def signature(self, sid):
        style = self.by_id[sid]
        kind = style.getAttribute("w:type") or "paragraph"
        found = self.chain_props(sid)
        if kind == "paragraph":
            found = {**self.doc_defaults(), **found}
        extra = ""
        if kind == "table":
            for item in reversed(self.chain(sid)):
                holder = item.cloneNode(True)
                literalise(holder, self.theme)
                extra += "".join(canonical(c) for c in kids(holder)
                                 if c.tagName in ("w:tblPr", "w:trPr", "w:tcPr", "w:tblStylePr"))
        found = {k: v for k, v in found.items() if k[1] != "w:lang"}
        return repr((kind, sorted(found.items()), extra))


def canonical(el):
    attrs = "".join(" %s=%r" % item for item in sorted(el.attributes.items())
                    if not item[0].startswith("w:rsid") and not item[0].startswith("xmlns"))
    return "<%s%s>%s</>" % (el.tagName, attrs, "".join(canonical(c) for c in kids(el)))


class Docx:
    def __init__(self, path):
        self.pkg = Package(path)
        check_supported(self.pkg, "docx")
        drop_macros(self.pkg)
        self.main = self.pkg.main
        self.body = kid(self.main.root, "w:body")
        if self.body is None:
            raise Friendly("\u201c%s\u201d has no document body." % self.pkg.label)
        if kid(self.body, "w:sectPr") is None:
            sect = make(self.main.dom, "w:sectPr")
            sect.appendChild(make(self.main.dom, "w:pgSz", w_w=12240, w_h=15840))
            sect.appendChild(make(self.main.dom, "w:pgMar", w_top=1440, w_right=1440, w_bottom=1440,
                                  w_left=1440, w_header=720, w_footer=720, w_gutter=0))
            self.body.appendChild(sect)
        self.styles_part = self.pkg.related(self.main, "styles") or self.create(
            "styles", "styles", "styles", "word/styles.xml")
        self.settings_part = self.pkg.related(self.main, "settings") or self.create(
            "settings", "settings", "settings", "word/settings.xml")
        self.theme = Theme(self.pkg.related(self.main, "theme"))
        self.styles = Styles(self.styles_part.dom, self.theme)

    def part(self, kind):
        return self.pkg.related(self.main, kind)

    def create(self, kind, root, ctype_name, wanted):
        xml = '<w:%s xmlns:w="%s" xmlns:r="%s"/>' % (root, W_NS, REL_NS)
        part = self.pkg.new_part(wanted, WML + ctype_name + "+xml", xml.encode())
        self.main.add_rel(OFFICE_REL + kind, part.name)
        return part

    def headers_and_footers(self):
        return [self.pkg.parts[r.target] for r in self.main.rels if r.kind in ("header", "footer")]

    def stories(self):
        """Every XML tree of this document that can hold paragraphs."""
        parts = [self.main] + self.headers_and_footers()
        parts += [p for p in (self.part("footnotes"), self.part("endnotes"), self.part("comments")) if p]
        return parts

    def sections(self):
        found = []
        for child in kids(self.body):
            if child.tagName == "w:sectPr":
                found.append(child)
            else:
                found += [e for e in walk(child) if e.tagName == "w:sectPr"
                          and e.parentNode.tagName == "w:pPr" and e.parentNode.parentNode.tagName == "w:p"]
        return found

    def setting(self, tag):
        return kid(self.settings_part.root, tag)

    def even_and_odd(self):
        el = self.setting("w:evenAndOddHeaders")
        return el is not None and el.getAttribute("w:val") not in ("0", "false", "off")

    def real_notes(self, kind):
        part = self.part(kind + "s")
        if part is None:
            return []
        return [n for n in kids(part.root, "w:" + kind)
                if n.getAttribute("w:type") in ("", "normal")]


# -- sections, headers and footers

def empty_story(doc, is_header):
    """A header or footer with nothing in it, as small as Word allows."""
    tag = "hdr" if is_header else "ftr"
    xml = ('<w:%s xmlns:w="%s" xmlns:r="%s"><w:p><w:pPr><w:spacing w:before="0" w:after="0" w:line="20" '
           'w:lineRule="exact"/><w:rPr><w:sz w:val="2"/><w:szCs w:val="2"/></w:rPr></w:pPr></w:p></w:%s>'
           % (tag, W_NS, REL_NS, tag))
    kind = "header" if is_header else "footer"
    part = doc.pkg.new_part("word/%s1.xml" % kind, WML + kind + "+xml", xml.encode())
    return doc.main.add_rel(OFFICE_REL + kind, part.name)


def header_reference(sect, tag, kind):
    for ref in kids(sect, tag):
        if ref.getAttribute("w:type") == kind:
            return ref
    return None


def set_header(doc, sect, tag, kind, rid):
    ref = make(sect.ownerDocument, tag, w_type=kind)
    set_rid(ref, rid)
    sect.insertBefore(ref, sect.firstChild)


def header_slots(doc):
    """(tag, type) pairs that some section of the file defines."""
    return {(ref.tagName, ref.getAttribute("w:type") or "default") for sect in doc.sections()
            for ref in kids(sect) if ref.tagName in ("w:headerReference", "w:footerReference")}


def isolate_headers(doc, is_first_file, even_odd, inherited):
    """Stop a file's sections from inheriting the previous file's headers.

    An empty header is added only where an earlier file has something to pass
    on: even an empty one can move the text when the margin is tight.
    """
    had_even = doc.even_and_odd()
    unused = [] if is_first_file else [
        ("w:" + name, "w:%sReference" % name) for name in ("header", "footer")
        if not any(tag == "w:%sReference" % name for tag, _ in header_slots(doc))
        and any(tag == "w:%sReference" % name for tag, _ in inherited)]
    for sect in doc.sections():
        margins = kid(sect, "w:pgMar")
        for attr, _ in unused:
            # Nothing is printed there, so move it where it cannot push the text.
            if margins is not None:
                margins.setAttribute(attr, "0")
    for index, sect in enumerate(doc.sections()):
        for tag in ("w:headerReference", "w:footerReference"):
            is_header = tag == "w:headerReference"
            if index == 0 and not is_first_file:
                for kind in ("default", "first"):
                    if (tag, kind) in inherited and header_reference(sect, tag, kind) is None:
                        set_header(doc, sect, tag, kind, empty_story(doc, is_header))
            if not even_odd:
                continue
            default = header_reference(sect, tag, "default")
            even = header_reference(sect, tag, "even")
            if had_even:
                if index == 0 and (tag, "even") in inherited and even is None:
                    set_header(doc, sect, tag, "even", empty_story(doc, is_header))
                continue
            # This file shows the same header on every page: repeat it on even ones.
            if even is not None:
                remove(even)
            if default is not None:
                source = doc.pkg.parts[doc.main.rel(default.getAttribute("r:id")).target]
                twin = doc.pkg.new_part(source.name, source.ctype, serialise(source.dom))
                twin.rels = [copy.copy(r) for r in source.rels]
                set_header(doc, sect, tag, "even",
                           doc.main.add_rel(OFFICE_REL + ("header" if is_header else "footer"), twin.name))
            elif index == 0 and ((tag, "even") in inherited or (tag, "default") in inherited):
                set_header(doc, sect, tag, "even", empty_story(doc, is_header))


def note_settings(doc, kind):
    el = doc.setting("w:%sPr" % kind)
    if el is None:
        return {}
    return {c.tagName: c.getAttribute("w:val") for c in kids(el) if c.tagName in ("w:numFmt", "w:numStart")}


def isolate_notes(doc, base, is_first_file, any_endnotes):
    """Footnote numbering restarts, and endnotes stay, with their own file."""
    sections = doc.sections()
    for kind in ("footnote", "endnote"):
        if not doc.real_notes(kind):
            continue
        own, shared = note_settings(doc, kind), note_settings(base, kind)
        default_format = "decimal" if kind == "footnote" else "lowerRoman"
        for index, sect in enumerate(sections):
            wanted = {}
            fmt = own.get("w:numFmt", default_format)
            if not is_first_file and fmt != shared.get("w:numFmt", default_format):
                wanted["w:numFmt"] = fmt
            if index == 0 and not is_first_file:
                wanted["w:numStart"] = own.get("w:numStart", "1")
                wanted["w:numRestart"] = "eachSect"
            if wanted:
                holder = ensure(sect, "w:%sPr" % kind, SECT_ORDER)
                for tag, value in wanted.items():
                    ensure(holder, tag, NOTE_PR_ORDER).setAttribute("w:val", value)
    if any_endnotes:
        for sect in sections[:-1]:
            ensure(sect, "w:noEndnote", SECT_ORDER)


def start_on_new_page(sect):
    ensure(sect, "w:type", SECT_ORDER).setAttribute("w:val", "nextPage")


def close_base_section(base):
    """Turn the body-level sectPr into a paragraph-level one, ready to append."""
    body = base.body
    sect = kid(body, "w:sectPr")
    body.removeChild(sect)
    blocks = [c for c in kids(body) if c.tagName not in ("w:bookmarkStart", "w:bookmarkEnd")]
    last = blocks[-1] if blocks else None
    if last is None or last.tagName != "w:p" or path_to(last, "w:pPr", "w:sectPr") is not None:
        last = body.appendChild(make(base.main.dom, "w:p"))
    ppr = kid(last, "w:pPr")
    if ppr is None:
        ppr = make(base.main.dom, "w:pPr")
        last.insertBefore(ppr, last.firstChild)
    insert_ordered(ppr, sect, PPR_ORDER)


# -- styles

def linked_copies(source, copies):
    """A paragraph style and its linked character style move together."""
    for sid in list(copies):
        partner = val(source.by_id[sid], "w:link")
        if partner in source.by_id:
            copies.add(partner)
    for sid, style in source.by_id.items():
        if val(style, "w:link") in copies:
            copies.add(sid)


def plan_styles(source, target, numbered, known):
    """Decide, for each source style, which target style stands for it.

    Returns ({source id: target id}, ids that must be copied). known maps a
    (name, signature) seen earlier to the style it became.
    """
    mapping, copies, signatures = {}, set(), {}
    by_name = {val(s, "w:name").lower(): sid for sid, s in target.by_id.items()}
    for sid, style in source.by_id.items():
        name = val(style, "w:name").lower()
        signatures[sid] = source.signature(sid)
        if sid in numbered or source.num_of(sid):
            copies.add(sid)
            continue
        earlier = known.get((name, signatures[sid]))
        candidate = sid if sid in target.by_id else by_name.get(name)
        if candidate and not target.num_of(candidate) and target.signature(candidate) == signatures[sid]:
            mapping[sid] = candidate
        elif earlier:
            mapping[sid] = earlier
        else:
            copies.add(sid)
    linked_copies(source, copies)
    taken = {s.lower() for s in target.by_id} | {s.lower() for s in source.by_id}
    names = set(target.names)
    for sid in copies:
        style = source.by_id[sid]
        name = val(style, "w:name") or sid
        new_id, new_name, n = sid, name, 1
        while new_id.lower() in {s.lower() for s in target.by_id} or new_name.lower() in names or (
                n > 1 and new_id.lower() in taken):
            n += 1
            new_id, new_name = "%s_%d" % (sid, n), "%s (%d)" % (name, n)
        taken.add(new_id.lower())
        names.add(new_name.lower())
        mapping[sid] = new_id
        if sid not in numbered and not source.num_of(sid):
            known[(name.lower(), signatures[sid])] = new_id
    return mapping, copies


def style_refs(root):
    for el in walk(root):
        if el.tagName in ("w:pStyle", "w:rStyle", "w:tblStyle", "w:basedOn", "w:next", "w:link",
                          "w:styleLink", "w:numStyleLink"):
            yield el


def rename_style_refs(root, mapping):
    for el in style_refs(root):
        old = el.getAttribute("w:val")
        if old in mapping:
            el.setAttribute("w:val", mapping[old])


def stamp_default_styles(doc, mapping, target):
    """Paragraphs and tables without a style meant this file's default one."""
    para = doc.styles.defaults.get("paragraph")
    table = doc.styles.defaults.get("table")
    stamp_para = para and mapping.get(para) != target.defaults.get("paragraph")
    stamp_table = table and mapping.get(table) != target.defaults.get("table")
    for part in doc.stories():
        for el in walk(part.root):
            if el.tagName == "w:p" and stamp_para:
                ppr = kid(el, "w:pPr")
                if ppr is None:
                    ppr = make(part.dom, "w:pPr")
                    el.insertBefore(ppr, el.firstChild)
                if kid(ppr, "w:pStyle") is None:
                    insert_ordered(ppr, make(part.dom, "w:pStyle", w_val=para), PPR_ORDER)
            elif el.tagName == "w:tbl" and stamp_table:
                tblpr = kid(el, "w:tblPr")
                if tblpr is not None and kid(tblpr, "w:tblStyle") is None:
                    tblpr.insertBefore(make(part.dom, "w:tblStyle", w_val=table), tblpr.firstChild)


def nearest_table(el):
    node = el.parentNode
    while node is not None and node.nodeType == ELEMENT:
        if node.tagName == "w:tbl":
            return node
        node = node.parentNode
    return None


def keep_table_formatting(doc, mapping, merged):
    """Table styles rank below paragraph styles but above document defaults.

    When a paragraph style in the merged file now spells out something that used
    to come from this file's defaults, it would beat the table style, so the
    table's value is written on the paragraph or run itself.
    """
    source = doc.styles
    cache = {}

    def chain(styles, sid):
        key = (id(styles), sid)
        if key not in cache:
            cache[key] = styles.chain_props(sid) if sid else {}
        return cache[key]

    for part in doc.stories():
        for p in find_all(part.root, "w:p"):
            table = nearest_table(p)
            if table is None:
                continue
            table_sid = val(table, "w:tblPr", "w:tblStyle") or source.defaults.get("table")
            from_table = chain(source, table_sid)
            if not from_table:
                continue
            para_sid = val(p, "w:pPr", "w:pStyle") or source.defaults.get("paragraph")
            target_sid = mapping.get(para_sid, para_sid)
            shadowed = {k: v for k, v in from_table.items()
                        if k in chain(merged, target_sid) and k not in chain(source, para_sid)}
            if not shadowed:
                continue
            direct = props(kid(p, "w:pPr"), "p")
            for key, value in shadowed.items():
                if key[0] == "p" and key not in direct:
                    ppr = kid(p, "w:pPr")
                    if ppr is None:
                        ppr = make(part.dom, "w:pPr")
                        p.insertBefore(ppr, p.firstChild)
                    set_prop(part.dom, ppr, key, value)
            for run in find_all(p, "w:r"):
                rpr = kid(run, "w:rPr")
                have = props(rpr, "r")
                run_style = chain(source, val(run, "w:rPr", "w:rStyle"))
                for key, value in shadowed.items():
                    if key[0] == "r" and key not in have and key not in run_style:
                        if rpr is None:
                            rpr = make(part.dom, "w:rPr")
                            run.insertBefore(rpr, run.firstChild)
                        set_prop(part.dom, rpr, key, value)


def defaults_difference(source, target):
    """What must be written into copied root styles to replace the lost defaults."""
    own, shared = source.doc_defaults(), target.doc_defaults()
    wanted = {}
    for key in set(own) | set(shared):
        if key[1] == "w:lang" or own.get(key) == shared.get(key):
            continue
        if key in own:
            wanted[key] = own[key]
        elif key in NEUTRAL:
            wanted[key] = NEUTRAL[key]
    return wanted


def copy_styles(doc, mapping, copies, target, difference):
    dom = target.dom
    added = []
    for sid, style in doc.styles.by_id.items():
        if sid not in copies:
            continue
        new = dom.importNode(style, True)
        new_id = mapping[sid]
        if new_id != sid:
            old_name = val(new, "w:name") or sid
            suffix = new_id.rsplit("_", 1)[-1]
            ensure(new, "w:name", STYLE_ORDER).setAttribute("w:val", "%s (%s)" % (old_name, suffix))
            heading = re.fullmatch(r"heading (\d)", old_name.lower())
            if heading:      # no longer "built in": keep it in the navigation pane
                ppr = ensure(new, "w:pPr", STYLE_ORDER)
                if kid(ppr, "w:outlineLvl") is None:
                    insert_ordered(ppr, make(dom, "w:outlineLvl", w_val=int(heading.group(1)) - 1), PPR_ORDER)
        new.setAttribute("w:styleId", new_id)
        if new.hasAttribute("w:default"):
            new.removeAttribute("w:default")
        for el in [new] + [e for e in style_refs(new)]:
            if el is not new:
                old = el.getAttribute("w:val")
                el.setAttribute("w:val", mapping.get(old, old))
        kind = new.getAttribute("w:type") or "paragraph"
        if kind == "paragraph" and not val(new, "w:basedOn"):
            for key, value in difference.items():
                holder = ensure(new, "w:pPr" if key[0] == "p" else "w:rPr", STYLE_ORDER)
                if key not in props(holder, key[0]):
                    set_prop(dom, holder, key, value)
        target.dom.documentElement.appendChild(new)
        target.by_id[new_id] = new
        target.names.add(val(new, "w:name").lower())
        added.append(new)
    if added:
        adopt_namespaces(dom, doc.styles.dom, added)


def trim_opening_space(doc, styles):
    """"Automatic" spacing is nothing at the start of a document but a blank
    line elsewhere, so pin it to zero for a file's opening paragraph."""
    first = next((c for c in kids(doc.body) if c.tagName in ("w:p", "w:tbl")), None)
    if first is None or first.tagName != "w:p":
        return
    sid = val(first, "w:pPr", "w:pStyle") or styles.defaults.get("paragraph")
    found = dict(styles.chain_props(sid))
    found.update(props(kid(first, "w:pPr"), "p"))
    if found.get(("p", "w:spacing", "w:beforeAutospacing")) not in ("1", "true", "on"):
        return
    ppr = kid(first, "w:pPr")
    if ppr is None:
        ppr = make(doc.main.dom, "w:pPr")
        first.insertBefore(ppr, first.firstChild)
    for attr in ("w:before", "w:beforeAutospacing"):
        set_prop(doc.main.dom, ppr, ("p", "w:spacing", attr), "0")


# -- numbering

def numbering_styles(part):
    """Paragraph styles that a numbering level points back to."""
    if part is None:
        return set()
    return {el.getAttribute("w:val")
            for el in find_all(part.root, "w:pStyle", "w:styleLink", "w:numStyleLink")}


def int_attr(el, name, default=0):
    try:
        return int(el.getAttribute(name))
    except ValueError:
        return default


def next_id(elements, attr, start=0):
    return max([int_attr(e, attr) for e in elements], default=start - 1) + 1


def merge_numbering(base, doc):
    """Move list definitions across under fresh ids; returns {old numId: new}."""
    source = doc.part("numbering")
    if source is None:
        return {}
    target = base.part("numbering") or base.create("numbering", "numbering", "numbering", "word/numbering.xml")
    troot, sroot = target.root, source.root
    for el in kids(troot, "w:numIdMacAtCleanup"):
        remove(el)
    abstract_base = next_id(kids(troot, "w:abstractNum"), "w:abstractNumId")
    num_base = next_id(kids(troot, "w:num"), "w:numId", 1)
    picture_base = next_id(kids(troot, "w:numPicBullet"), "w:numPicBulletId")
    used_nsids = {val(a, "w:nsid") for a in kids(troot, "w:abstractNum")}
    remap_relationships(base, target, doc, source, sroot)
    abstract_ids, num_ids, picture_ids, moved = {}, {}, {}, []

    for offset, bullet in enumerate(kids(sroot, "w:numPicBullet")):
        picture_ids[bullet.getAttribute("w:numPicBulletId")] = str(picture_base + offset)
        bullet.setAttribute("w:numPicBulletId", str(picture_base + offset))
    for el in find_all(sroot, "w:lvlPicBulletId"):
        el.setAttribute("w:val", picture_ids.get(el.getAttribute("w:val"), el.getAttribute("w:val")))
    for offset, abstract in enumerate(kids(sroot, "w:abstractNum")):
        abstract_ids[abstract.getAttribute("w:abstractNumId")] = str(abstract_base + offset)
        abstract.setAttribute("w:abstractNumId", str(abstract_base + offset))
        nsid = kid(abstract, "w:nsid")
        if nsid is not None:
            while nsid.getAttribute("w:val") in used_nsids:
                nsid.setAttribute("w:val", "%08X" % random.randrange(1, 0x7FFFFFFF))
            used_nsids.add(nsid.getAttribute("w:val"))
    for offset, num in enumerate(kids(sroot, "w:num")):
        num_ids[num.getAttribute("w:numId")] = str(num_base + offset)
        num.setAttribute("w:numId", str(num_base + offset))
        link = kid(num, "w:abstractNumId")
        link.setAttribute("w:val", abstract_ids.get(link.getAttribute("w:val"), link.getAttribute("w:val")))
        for name in list(num.attributes.keys()):
            if name.endswith(":durableId"):
                num.removeAttribute(name)

    def place(tag, before):
        for element in kids(sroot, tag):
            node = target.dom.importNode(element, True)
            anchor = next((c for c in kids(troot) if c.tagName in before), None)
            troot.insertBefore(node, anchor)
            moved.append(node)

    place("w:numPicBullet", ("w:abstractNum", "w:num"))
    place("w:abstractNum", ("w:num",))
    place("w:num", ())
    adopt_namespaces(target.dom, source.dom, moved)
    return num_ids


def renumber_list_refs(roots, num_ids):
    for root in roots:
        for el in find_all(root, "w:numId"):
            old = el.getAttribute("w:val")
            if old != "0":
                el.setAttribute("w:val", num_ids.get(old, "0"))


# -- relationships

def remap_relationships(base, target_part, doc, source_part, root, memo=None):
    """Re-home the links used by XML that moves from source_part to target_part."""
    memo = {} if memo is None else memo
    memo.setdefault(doc.main.name, base.main.name)
    new_ids = {}
    for el, name in list(r_attributes(root)):
        old = el.getAttribute(name)
        rel = source_part.rel(old)
        if rel is None:
            el.removeAttribute(name)
            continue
        if old not in new_ids:
            target = rel.target if rel.external else copy_tree(doc.pkg, base.pkg, doc.pkg.parts[rel.target], memo)
            new_ids[old] = target_part.add_rel(rel.type, target, rel.external)
        el.setAttribute(name, new_ids[old])
    # SmartArt data names its cached drawing by a relationship id of the host part.
    for rel in source_part.rels:
        if rel.kind != "diagramDrawing":
            continue
        drawing = copy_tree(doc.pkg, base.pkg, doc.pkg.parts[rel.target], memo)
        new_ids[rel.id] = target_part.add_rel(rel.type, drawing)
    for rel in source_part.rels:
        if rel.kind != "diagramData" or rel.id not in new_ids:
            continue
        data = base.pkg.parts[target_part.rel(new_ids[rel.id]).target]
        for el in find_all(data.root, "dsp:dataModelExt"):
            if el.getAttribute("relId") in new_ids:
                el.setAttribute("relId", new_ids[el.getAttribute("relId")])
    return memo


# -- ids, bookmarks and fields

REVISION_TAGS = ("w:ins", "w:del", "w:moveFrom", "w:moveTo", "w:rPrChange", "w:pPrChange", "w:sectPrChange",
                 "w:tblPrChange", "w:trPrChange", "w:tcPrChange", "w:tblGridChange", "w:numberingChange",
                 "w:cellIns", "w:cellDel", "w:cellMerge", "w:tblPrExChange",
                 "w:moveFromRangeStart", "w:moveToRangeStart", "w:customXmlInsRangeStart",
                 "w:customXmlDelRangeStart", "w:permStart")
RANGE_ENDS = {"w:moveFromRangeEnd": "w:moveFromRangeStart", "w:moveToRangeEnd": "w:moveToRangeStart",
              "w:customXmlInsRangeEnd": "w:customXmlInsRangeStart",
              "w:customXmlDelRangeEnd": "w:customXmlDelRangeStart", "w:permEnd": "w:permStart"}


class Ids:
    """Numbers already taken in the merged document."""

    def __init__(self):
        self.bookmark = 0
        self.revision = 0
        self.drawing = 0
        self.para = set()
        self.names = set()
        self.sdt = set()
        self.shapes = set()
        self.objects = set()

    def take_bookmarks(self, roots):
        """Renumber bookmarks and rename repeats; returns {old name: new name}."""
        renames, numbers = {}, {}
        for root in roots:
            for el in find_all(root, "w:bookmarkStart", "w:bookmarkEnd"):
                old = el.getAttribute("w:id")
                if el.getAttribute("w:name") == "_GoBack":
                    numbers[old] = None
                    remove(el)
                    continue
                if el.tagName == "w:bookmarkEnd":
                    if old in numbers and numbers[old] is None:
                        remove(el)
                    elif old in numbers:
                        el.setAttribute("w:id", numbers[old])
                    else:
                        remove(el)
                    continue
                self.bookmark += 1
                numbers[old] = str(self.bookmark)
                el.setAttribute("w:id", numbers[old])
                name = el.getAttribute("w:name")
                new, n = name, 1
                while new.lower() in self.names:
                    n += 1
                    new = "%s_%d" % (name[:40 - len(str(n)) - 1], n)
                self.names.add(new.lower())
                if new != name:
                    renames[name] = new
                    el.setAttribute("w:name", new)
        return renames

    def take_ids(self, roots):
        shape_renames = {}
        para_renames = {}
        for root in roots:
            revisions = {}
            for el in walk(root):
                tag = el.tagName
                if tag in ("wp:docPr",):
                    self.drawing += 1
                    el.setAttribute("id", str(self.drawing))
                elif tag in REVISION_TAGS and el.hasAttribute("w:id"):
                    self.revision += 1
                    revisions[(tag, el.getAttribute("w:id"))] = str(self.revision)
                    el.setAttribute("w:id", str(self.revision))
                elif tag in RANGE_ENDS:
                    key = (RANGE_ENDS[tag], el.getAttribute("w:id"))
                    if key in revisions:
                        el.setAttribute("w:id", revisions[key])
                elif tag == "w:id" and el.parentNode.tagName == "w:sdtPr":
                    value = el.getAttribute("w:val")
                    while value in self.sdt:
                        value = str(random.randrange(1, 0x7FFFFFFF))
                    self.sdt.add(value)
                    el.setAttribute("w:val", value)
                elif tag.startswith("v:") and tag != "v:shapetype" and el.hasAttribute("id"):
                    old = el.getAttribute("id")
                    new, n = old, 1
                    while new in self.shapes:
                        n += 1
                        new = "%s_%d" % (old, n)
                    self.shapes.add(new)
                    if new != old:
                        el.setAttribute("id", new)
                        shape_renames[old] = new
                        if el.hasAttribute("o:spid"):
                            el.setAttribute("o:spid", "_x0000_s%d" % random.randrange(100000, 9999999))
                elif tag == "o:OLEObject":
                    value = el.getAttribute("ObjectID")
                    while value in self.objects:
                        value = "_%d" % random.randrange(10 ** 9, 2 * 10 ** 9)
                    self.objects.add(value)
                    el.setAttribute("ObjectID", value)
                if el.hasAttribute("w14:paraId"):
                    old = el.getAttribute("w14:paraId")
                    new = old
                    while new in self.para:
                        new = "%08X" % random.randrange(1, 0x7FFFFFFF)
                    self.para.add(new)
                    if new != old:
                        el.setAttribute("w14:paraId", new)
                        para_renames[old] = new
        if shape_renames:
            for root in roots:
                for el in find_all(root, "o:OLEObject"):
                    old = el.getAttribute("ShapeID")
                    el.setAttribute("ShapeID", shape_renames.get(old, old))
        return para_renames


def fields(root):
    """Each field as (instruction, function that replaces the instruction)."""
    for el in find_all(root, "w:fldSimple"):
        yield el.getAttribute("w:instr"), lambda text, el=el: el.setAttribute("w:instr", text)
    # A complex field's instruction can be split over several runs.
    stack, complete = [], []
    for el in walk(root):
        if el.tagName == "w:fldChar":
            kind = el.getAttribute("w:fldCharType")
            if kind == "begin":
                stack.append([[], True])
            elif stack and kind == "separate":
                stack[-1][1] = False
            elif stack and kind == "end":
                complete.append(stack.pop()[0])
        elif el.tagName in ("w:instrText", "w:delInstrText") and stack and stack[-1][1]:
            stack[-1][0].append(el)
    complete.sort(key=lambda nodes: 0 if nodes else 1)
    for nodes in complete:
        if not nodes:
            continue
        def replace(text, nodes=nodes):
            for i, node in enumerate(nodes):
                while node.firstChild:
                    node.removeChild(node.firstChild)
                node.appendChild(node.ownerDocument.createTextNode(text if i == 0 else ""))
                node.setAttribute("xml:space", "preserve")
        yield "".join(c.data for n in nodes for c in n.childNodes if c.nodeType == Node.TEXT_NODE), replace


def rewrite_fields(doc, renames, mapping, single_restarting_section):
    """Point fields at renamed bookmarks and styles; keep captions per file."""
    renamed_headings = any(old != new and old.lower().startswith("heading") for old, new in mapping.items())
    seen_sequences = set()
    for part in doc.stories():
        for instruction, replace in list(fields(part.root)):
            words = instruction.split()
            if not words:
                continue
            code, text = words[0].upper(), instruction
            if renames and code in ("REF", "PAGEREF", "NOTEREF", "HYPERLINK", "TOC"):
                for old, new in renames.items():
                    text = re.sub(r'(?<![\w])%s(?![\w])' % re.escape(old), new, text)
            if code == "TOC" and renamed_headings and "\\u" not in text:
                text = text.rstrip() + " \\u "
            if code == "SEQ" and len(words) > 1 and words[1] not in seen_sequences:
                seen_sequences.add(words[1])
                if "\\r" not in text and "\\c" not in text:
                    text = text.rstrip() + " \\r 1 "
            if code == "NUMPAGES" and single_restarting_section:
                text = text.replace("NUMPAGES", "SECTIONPAGES")
            if text != instruction:
                replace(text)
        for el in find_all(part.root, "w:hyperlink"):
            anchor = el.getAttribute("w:anchor")
            if anchor in renames:
                el.setAttribute("w:anchor", renames[anchor])


# -- footnotes, endnotes and comments

def ensure_note_part(base, doc, kind):
    """The base's notes part, creating it (with the separators) if needed."""
    part = base.part(kind + "s")
    if part is not None:
        return part
    source = doc.part(kind + "s")
    part = base.create(kind + "s", kind + "s", kind + "s", "word/%ss.xml" % kind)
    adopt_namespaces(part.dom, source.dom, [])
    holder = ensure(base.settings_part.root, "w:%sPr" % kind, SETTINGS_ORDER)
    for note in kids(source.root, "w:" + kind):
        if note.getAttribute("w:type") not in ("", "normal"):
            part.root.appendChild(part.dom.importNode(note, True))
            if not any(c.getAttribute("w:id") == note.getAttribute("w:id") for c in kids(holder, "w:" + kind)):
                insert_ordered(holder, make(base.settings_part.dom, "w:" + kind,
                                            w_id=note.getAttribute("w:id")), NOTE_PR_ORDER)
    return part


def merge_notes(base, doc, kind, memo):
    notes = doc.real_notes(kind)
    ids = {}
    if notes:
        part = ensure_note_part(base, doc, kind)
        source = doc.part(kind + "s")
        number = max(next_id(kids(part.root, "w:" + kind), "w:id"), 1)
        for note in notes:
            ids[note.getAttribute("w:id")] = str(number)
            note.setAttribute("w:id", str(number))
            number += 1
            remap_relationships(base, part, doc, source, note, memo)
        moved = [part.root.appendChild(part.dom.importNode(n, True)) for n in notes]
        adopt_namespaces(part.dom, source.dom, moved)
    for ref in find_all(doc.body, "w:%sReference" % kind):
        if ref.getAttribute("w:id") in ids:
            ref.setAttribute("w:id", ids[ref.getAttribute("w:id")])
        else:
            remove(ref)


def renumber_comments(doc, start):
    part = doc.part("comments")
    ids = {}
    if part is not None:
        for offset, comment in enumerate(kids(part.root, "w:comment")):
            ids[comment.getAttribute("w:id")] = str(start + offset)
            comment.setAttribute("w:id", str(start + offset))
    for el in find_all(doc.body, "w:commentRangeStart", "w:commentRangeEnd", "w:commentReference"):
        new = ids.get(el.getAttribute("w:id"))
        if new is None:
            remove(el)
        else:
            el.setAttribute("w:id", new)


def merge_side_part(base, doc, kind):
    """Append the children of comments / commentsExtended / people."""
    source = doc.part(kind)
    if source is None or not kids(source.root):
        return
    target = base.part(kind)
    if target is None:
        name = base.pkg.free_name(source.name)
        target = base.pkg.clone(source, name)
        rel = next(r for r in doc.main.rels if r.kind == kind)
        target.rels = []
        for el in kids(target.root):
            remove(el)
        base.main.add_rel(rel.type, target.name)
    have = {e.getAttribute("w15:author") for e in kids(target.root)} if kind == "people" else set()
    moved = []
    for element in kids(source.root):
        if kind == "people" and element.getAttribute("w15:author") in have:
            continue
        moved.append(target.root.appendChild(target.dom.importNode(element, True)))
    adopt_namespaces(target.dom, source.dom, moved)


def drop_unmergeable(base):
    """Optional comment indexes that would fall out of step."""
    base.main.rels = [r for r in base.main.rels if r.kind not in ("commentsIds", "commentsExtensible")]


# -- fonts

# Fonts that the reader's computer has anyway.
INSTALLED_FONTS = {"arial", "times new roman", "courier new", "calibri", "cambria", "georgia", "verdana",
                   "tahoma", "trebuchet ms", "symbol", "wingdings"}


def merge_fonts(base, doc, shared_names):
    source = doc.part("fontTable")
    if source is None:
        return
    target = base.part("fontTable")
    if target is None:
        target = base.create("fontTable", "fonts", "fontTable", "word/fontTable.xml")
    have = {f.getAttribute("w:name").lower(): f for f in kids(target.root, "w:font")}
    memo, moved = {}, []
    for font in kids(source.root, "w:font"):
        embeds = [c for c in kids(font) if c.tagName.startswith("w:embed")]
        name = font.getAttribute("w:name").lower()
        # An embedded copy would take over the other files' text too.
        if name in INSTALLED_FONTS and name in shared_names:
            embeds = []
            font = font.cloneNode(True)
            for child in kids(font):
                if child.tagName.startswith("w:embed"):
                    remove(child)
        existing = have.get(name)
        if existing is not None and (not embeds or any(c.tagName.startswith("w:embed") for c in kids(existing))):
            continue
        remap_relationships(base, target, doc, source, font, memo)
        node = target.dom.importNode(font, True)
        # Without a family class, a missing "... Sans" can be replaced by a serif.
        family = kid(node, "w:family")
        if family is not None and family.getAttribute("w:val") == "auto" and "sans" in name:
            family.setAttribute("w:val", "swiss")
        if existing is None:
            target.root.appendChild(node)
        else:
            target.root.replaceChild(node, existing)
        have[font.getAttribute("w:name").lower()] = node
        moved.append(node)
        if embeds and base.setting("w:embedTrueTypeFonts") is None:
            ensure(base.settings_part.root, "w:embedTrueTypeFonts", SETTINGS_ORDER)
    adopt_namespaces(target.dom, source.dom, moved)


# -- drawings and theme

def localise_theme(base, doc):
    """This file's theme differs from the base's: spell its choices out."""
    theme_part = doc.pkg.related(doc.main, "theme")
    if theme_part is None or doc.theme == base.theme:
        return
    roots = [p.root for p in doc.stories()]
    numbering = doc.part("numbering")
    if numbering is not None:
        roots.append(numbering.root)
    roots.append(doc.styles_part.root)
    for part in list(doc.pkg.parts.values()):
        if part.ctype.endswith(("diagramDrawing+xml", "diagramColors+xml", "diagramData+xml")) or \
                "diagrams/drawing" in part.name or "diagrams/data" in part.name:
            roots.append(part.root)
        elif part.ctype.endswith("drawingml.chart+xml") and not part.rels_of("themeOverride"):
            # The override is what Word reads; LibreOffice needs the literal values.
            add_theme_override(doc, part, theme_part)
            roots.append(part.root)
    for root in roots:
        literalise(root, doc.theme)
        name_shape_fonts(root, doc.theme)


def name_shape_fonts(root, theme):
    """SmartArt text takes its font from the shape style; write it on the runs."""
    for shape in find_all(root, "dsp:sp"):
        reference = path_to(shape, "dsp:style", "a:fontRef")
        if reference is None or reference.getAttribute("idx") not in ("major", "minor"):
            continue
        face = theme.fonts.get(reference.getAttribute("idx") + "Ascii")
        for run in find_all(shape, "a:rPr", "a:endParaRPr"):
            if face and kid(run, "a:latin") is None:
                insert_ordered(run, make(root.ownerDocument, "a:latin", typeface=face), RPR_A_ORDER)


def add_theme_override(doc, chart, theme_part):
    """Charts may carry their own theme, which keeps their colours and fonts."""
    elements = kid(theme_part.root, "a:themeElements")
    body = "".join(serialise_fragment(c) for c in kids(elements))
    xml = ('<?xml version="1.0" encoding="UTF-8" standalone="yes"?><a:themeOverride '
           'xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main" xmlns:r="%s">%s</a:themeOverride>'
           % (REL_NS, body))
    part = doc.pkg.new_part("word/theme/themeOverride1.xml",
                            "application/vnd.openxmlformats-officedocument.themeOverride+xml", xml.encode())
    chart.add_rel(OFFICE_REL + "themeOverride", part.name)


def serialise_fragment(el):
    holder = minidom.Document()
    holder.appendChild(holder.importNode(el, True))
    return serialise(holder).decode("utf-8").split("?>", 1)[1].strip()


# -- the merge itself

def clean_source(doc):
    """Drop what cannot travel: data bindings, the glossary, custom XML links."""
    for part in doc.stories():
        for el in find_all(part.root, "w:dataBinding", "w15:dataBinding"):
            remove(el)


def append_document(base, doc, ids, known_styles, flags):
    clean_source(doc)
    localise_theme(base, doc)
    numbered = numbering_styles(doc.part("numbering"))
    mapping, copies = plan_styles(doc.styles, base.styles, numbered, known_styles)
    difference = defaults_difference(doc.styles, base.styles)
    sections = doc.sections()
    restarts = len(sections) == 1 and path_to(sections[0], "w:pgNumType") is not None \
        and sections[0].getElementsByTagName("w:pgNumType")[0].hasAttribute("w:start")

    isolate_headers(doc, False, flags["even_odd"], flags["headers"])
    flags["headers"] |= header_slots(doc)
    isolate_notes(doc, base, False, flags["endnotes"])
    start_on_new_page(doc.sections()[0])

    copy_styles(doc, mapping, copies, base.styles, difference)
    keep_table_formatting(doc, mapping, base.styles)
    stamp_default_styles(doc, mapping, base.styles)
    num_ids = merge_numbering(base, doc)
    roots = [p.root for p in doc.stories()]
    renumber_list_refs(roots, num_ids)
    for root in roots:
        rename_style_refs(root, mapping)
    # Copied styles still carry this file's list ids.
    renumber_list_refs([base.styles.by_id[mapping[sid]] for sid in copies], num_ids)
    numbering = base.part("numbering")
    if numbering is not None and num_ids:
        first_new = min(int(v) for v in num_ids.values())
        moved_abstracts = {val(n, "w:abstractNumId") for n in kids(numbering.root, "w:num")
                           if int_attr(n, "w:numId") >= first_new}
        for abstract in kids(numbering.root, "w:abstractNum"):
            if abstract.getAttribute("w:abstractNumId") in moved_abstracts:
                rename_style_refs(abstract, mapping)

    renames = ids.take_bookmarks(roots)
    rewrite_fields(doc, renames, mapping, restarts)
    para_renames = ids.take_ids(roots)
    extended = doc.part("commentsExtended")
    if extended is not None:
        for el in walk(extended.root):
            for name in ("w15:paraId", "w15:paraIdParent"):
                if el.getAttribute(name) in para_renames:
                    el.setAttribute(name, para_renames[el.getAttribute(name)])

    memo = {}
    for kind in ("footnote", "endnote"):
        merge_notes(base, doc, kind, memo)
    comments = base.part("comments")
    renumber_comments(doc, next_id(kids(comments.root, "w:comment"), "w:id") if comments else 0)
    if doc.part("comments") is not None:
        for kind in ("comments", "commentsExtended", "people"):
            merge_side_part(base, doc, kind)

    trim_opening_space(doc, base.styles)
    remap_relationships(base, base.main, doc, doc.main, doc.body, memo)
    merge_fonts(base, doc, flags["shared_fonts"])
    close_base_section(base)
    moved = [base.body.appendChild(base.main.dom.importNode(c, True)) for c in kids(doc.body)]
    adopt_namespaces(base.main.dom, doc.main.dom, moved)


def merge_docx(paths, out):
    docs = [Docx(p) for p in paths]
    base = docs[0]
    fonts = [{f.getAttribute("w:name").lower() for f in kids(d.part("fontTable").root, "w:font")}
             if d.part("fontTable") else set() for d in docs]
    flags = {"shared_fonts": {n for i, names in enumerate(fonts) for n in names
                              if any(n in other for j, other in enumerate(fonts) if i != j)},
             "even_odd": any(d.even_and_odd() for d in docs),
             "endnotes": len(docs) > 1 and any(d.real_notes("endnote") for d in docs)}
    drop_unmergeable(base)
    if len(docs) > 1:
        # The base's own headers must be complete before anything follows it.
        isolate_headers(base, True, flags["even_odd"], set())
        flags["headers"] = header_slots(base)
        isolate_notes(base, base, True, flags["endnotes"])
    if flags["even_odd"]:
        switch = ensure(base.settings_part.root, "w:evenAndOddHeaders", SETTINGS_ORDER)
        if switch.hasAttribute("w:val"):
            switch.removeAttribute("w:val")
    if flags["endnotes"]:
        holder = ensure(base.settings_part.root, "w:endnotePr", SETTINGS_ORDER)
        ensure(holder, "w:pos", NOTE_PR_ORDER).setAttribute("w:val", "sectEnd")
        for sect in base.sections():
            for pr in kids(sect, "w:endnotePr"):
                for pos in kids(pr, "w:pos"):
                    remove(pos)

    ids = Ids()
    roots = [p.root for p in base.stories()]
    ids.take_bookmarks(roots)
    ids.take_ids(roots)
    known_styles = {}
    for doc in docs[1:]:
        append_document(base, doc, ids, known_styles, flags)

    base.main.ctype = WML + "document.main+xml"
    base.pkg.save(out)


# ================================================================ PPTX

PML = "application/vnd.openxmlformats-officedocument.presentationml."
P14 = "http://schemas.microsoft.com/office/powerpoint/2010/main"
SECTION_URI = "{521415D9-36F7-43E2-AB2F-B90AF26B5E84}"
PRESENTATION_ORDER = ["p:" + n for n in (
    "sldMasterIdLst notesMasterIdLst handoutMasterIdLst sldIdLst sldSz notesSz smartTags embeddedFontLst "
    "custShowLst photoAlbum custDataLst kinsoku defaultTextStyle modifyVerifier extLst").split()]
RPR_A_ORDER = ["a:" + n for n in (
    "ln noFill solidFill gradFill blipFill pattFill grpFill effectLst effectDag highlight uLnTx uLn uFillTx "
    "uFill latin ea cs sym hlinkClick hlinkMouseOver rtl extLst").split()]
PPR_A_ORDER = ["a:" + n for n in (
    "lnSpc spcBef spcAft buClrTx buClr buSzTx buSzPct buSzPts buFontTx buFont buNone buAutoNum buChar buBlip "
    "tabLst defRPr extLst").split()]
LEVELS = ["a:defPPr"] + ["a:lvl%dpPr" % i for i in range(1, 10)]
FILLS = ("a:noFill", "a:solidFill", "a:gradFill", "a:blipFill", "a:pattFill", "a:grpFill")

# attribute -> elements (by tag) whose value is a length or a point size
SCALED = {
    "a:off": ("x", "y"), "a:ext": ("cx", "cy"), "a:chOff": ("x", "y"), "a:chExt": ("cx", "cy"),
    "a:ln": ("w",), "a:lnL": ("w",), "a:lnR": ("w",), "a:lnT": ("w",), "a:lnB": ("w",),
    "a:lnTlToBr": ("w",), "a:lnBlToTr": ("w",), "a:uLn": ("w",),
    "a:outerShdw": ("dist", "blurRad"), "a:innerShdw": ("dist", "blurRad"), "a:prstShdw": ("dist",),
    "a:glow": ("rad",), "a:softEdge": ("rad",), "a:reflection": ("dist", "blurRad"), "a:blur": ("rad",),
    "a:sp3d": ("z", "extrusionH", "contourW"), "a:bevelT": ("w", "h"), "a:bevelB": ("w", "h"),
    "a:bodyPr": ("lIns", "tIns", "rIns", "bIns", "spcCol"), "wps:bodyPr": ("lIns", "tIns", "rIns", "bIns"),
    "a:gridCol": ("w",), "a:tr": ("h",), "a:tcPr": ("marL", "marR", "marT", "marB"),
    "a:tab": ("pos",), "a:tile": ("tx", "ty", "sx", "sy"), "p:oleObj": ("imgW", "imgH"),
    "a:spcPts": ("val",), "a:buSzPts": ("val",),
    "a:rPr": ("sz", "spc", "kern"), "a:defRPr": ("sz", "spc", "kern"), "a:endParaRPr": ("sz", "spc", "kern"),
}
INDENTS = ("marL", "marR", "indent", "defTabSz")
INSETS = {"lIns": 91440, "tIns": 45720, "rIns": 91440, "bIns": 45720}
CELL_MARGINS = {"marL": 91440, "marR": 91440, "marT": 45720, "marB": 45720}


class Scale:
    def __init__(self, source_size, target_size):
        (w, h), (tw, th) = source_size, target_size
        self.k = min(tw / w, th / h)
        self.dx, self.dy = (tw - w * self.k) / 2, (th - h * self.k) / 2

    def value(self, text, shift=0):
        try:
            return str(int(round(int(text) * self.k + shift)))
        except ValueError:
            return text

    def apply(self, root):
        """Scale every length under root; only top-level positions are shifted."""
        stack = [(root, False)]
        while stack:
            el, in_group = stack.pop()
            tag = el.tagName
            attrs = SCALED.get(tag)
            if attrs:
                positional = tag == "a:off" and not in_group
                for name in attrs:
                    if el.hasAttribute(name):
                        shift = (self.dx if name == "x" else self.dy) if positional else 0
                        new = self.value(el.getAttribute(name), shift)
                        if name == "sz":
                            new = str(min(400000, max(100, int(new))))
                        el.setAttribute(name, new)
            if tag == "a:pPr" or tag == "a:defPPr" or re.fullmatch(r"a:lvl\dpPr", tag):
                for name in INDENTS:
                    if el.hasAttribute(name):
                        el.setAttribute(name, self.value(el.getAttribute(name)))
            # Shapes inside a group live in the group's own coordinates.
            inside = in_group or tag in ("p:grpSp", "dsp:grpSp")
            for child in kids(el):
                # The group's own frame is positioned in its parent's coordinates.
                own = in_group if child.tagName in ("p:grpSpPr", "dsp:grpSpPr") else inside
                stack.append((child, own))


def placeholder_of(shape):
    for tag in ("p:nvSpPr", "p:nvGraphicFramePr", "p:nvPicPr"):
        found = path_to(shape, tag, "p:nvPr", "p:ph")
        if found is not None:
            return found
    return None


def explicit_insets(root, is_master):
    """Default margins are invisible in the XML, so write them before scaling."""
    for shape in find_all(root, "p:sp"):
        body = path_to(shape, "p:txBody", "a:bodyPr")
        if body is not None and (is_master or placeholder_of(shape) is None):
            for name, value in INSETS.items():
                if not body.hasAttribute(name):
                    body.setAttribute(name, str(value))
    for cell in find_all(root, "a:tc"):
        tcpr = kid(cell, "a:tcPr")
        if tcpr is None:
            tcpr = cell.appendChild(make(cell.ownerDocument, "a:tcPr"))
        for name, value in CELL_MARGINS.items():
            if not tcpr.hasAttribute(name):
                tcpr.setAttribute(name, str(value))


def scale_chart(part, scale):
    """Charts default to 10 pt text; write that down so it can be scaled too."""
    root = part.root
    if kid(root, "c:txPr") is None:
        xml = ('<c:txPr xmlns:c="http://schemas.openxmlformats.org/drawingml/2006/chart" '
               'xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main"><a:bodyPr/><a:p><a:pPr>'
               '<a:defRPr sz="1000"/></a:pPr><a:endParaRPr lang="en-US"/></a:p></c:txPr>')
        node = part.dom.importNode(minidom.parseString(xml).documentElement, True)
        order = ["c:date1904", "c:lang", "c:roundedCorners", "mc:AlternateContent", "c:style", "c:clrMapOvr",
                 "c:pivotSource", "c:protection", "c:chart", "c:spPr", "c:txPr", "c:externalData",
                 "c:printSettings", "c:userShapes", "c:extLst"]
        insert_ordered(root, node, order)
    scale.apply(root)


def text_levels(dts):
    """defaultTextStyle as {level tag: element}."""
    return {el.tagName: el for el in kids(dts)} if dts is not None else {}


def level_difference(source, base):
    """What source's level says that base's does not (attributes and children)."""
    if source is None:
        return {}, {}, {}
    def parts(level):
        attrs = dict(level.attributes.items()) if level is not None else {}
        para = {c.tagName: c for c in kids(level) if c.tagName != "a:defRPr"} if level is not None else {}
        run = kid(level, "a:defRPr")
        run_attrs = dict(run.attributes.items()) if run is not None else {}
        for c in kids(run) if run is not None else []:
            run_attrs["<%s>" % ("fill" if c.tagName in FILLS else c.tagName)] = c
        return attrs, para, run_attrs

    def differs(a, b):
        if b is None:
            return True
        if isinstance(a, str):
            return a != b
        return canonical(a) != canonical(b)

    return tuple({k: v for k, v in mine.items() if differs(v, theirs.get(k))}
                 for mine, theirs in zip(parts(source), parts(base)))


def push_text_defaults(root, difference):
    """Give free text boxes and tables the defaults their own deck had."""
    for el in find_all(root, "p:sp", "a:tc", "dsp:sp"):
        if el.tagName == "p:sp" and placeholder_of(el) is not None:
            continue
        body = kid(el, "p:txBody") or kid(el, "a:txBody") or kid(el, "dsp:txBody")
        if body is None:
            continue
        # A shape style or table style chooses colour and font over the defaults.
        styled = el.tagName == "a:tc" or path_to(el, "p:style", "a:fontRef") is not None
        dom = root.ownerDocument
        lst = kid(body, "a:lstStyle")
        if lst is None:
            lst = make(dom, "a:lstStyle")
            body.insertBefore(lst, kid(body, "a:p"))
        for tag, (attrs, para, run) in difference.items():
            level = ensure(lst, tag, LEVELS)
            for name, value in attrs.items():
                if not level.hasAttribute(name):
                    level.setAttribute(name, value)
            for name, child in para.items():
                if kid(level, name) is None:
                    insert_ordered(level, dom.importNode(child, True), PPR_A_ORDER)
            if not run:
                continue
            defrpr = ensure(level, "a:defRPr", PPR_A_ORDER)
            for name, value in run.items():
                if name.startswith("<"):
                    child_tag = name[1:-1]
                    if styled and child_tag in ("fill", "a:latin", "a:ea", "a:cs", "a:sym"):
                        continue
                    have = any(c.tagName == value.tagName or (child_tag == "fill" and c.tagName in FILLS)
                               for c in kids(defrpr))
                    if not have:
                        insert_ordered(defrpr, dom.importNode(value, True), RPR_A_ORDER)
                elif not defrpr.hasAttribute(name):
                    defrpr.setAttribute(name, value)


class Deck:
    def __init__(self, path):
        self.pkg = Package(path)
        check_supported(self.pkg, "pptx")
        drop_macros(self.pkg)
        self.main = self.pkg.main
        self.root = self.main.root
        size = kid(self.root, "p:sldSz")
        self.size = (int(size.getAttribute("cx")), int(size.getAttribute("cy"))) if size is not None \
            else (9144000, 6858000)
        self.slides = []               # (sldId, part name)
        for el in kids(kid(self.root, "p:sldIdLst") or self.root, "p:sldId"):
            rel = self.main.rel(el.getAttribute("r:id"))
            if rel is not None:
                self.slides.append((el.getAttribute("id"), rel.target))
        self.name = os.path.splitext(self.pkg.label)[0]

    def sections(self):
        """[(name, id, [sldId])] as saved in the file, or one for the whole deck."""
        found = []
        listed = set()
        for section in find_all(self.root, "p14:section"):
            members = [e.getAttribute("id") for e in find_all(section, "p14:sldId")]
            members = [m for m in members if m not in listed]
            listed.update(members)
            found.append([section.getAttribute("name"), section.getAttribute("id"), members])
        everything = [sld for sld, _ in self.slides]
        if not found:
            return [[self.name, "", everything]]
        for sld in everything:
            if sld not in listed:
                found[-1][2].append(sld)
        return found


def new_guid():
    h = "%032X" % random.getrandbits(128)
    return "{%s-%s-%s-%s-%s}" % (h[:8], h[8:12], h[12:16], h[16:20], h[20:])


def remove_dropped(part, dropped):
    """Delete the XML that pointed at links which were left behind."""
    for el, name in list(r_attributes(part.root)):
        if el.getAttribute(name) not in dropped:
            continue
        victim = el
        if el.tagName.endswith(":commentRel"):
            victim = el.parentNode
        if el.tagName in ("a:hlinkClick", "a:hlinkMouseOver", "a:hlinkHover") or victim is not el \
                or el.tagName in ("p:custData", "p:tags"):
            parent = victim.parentNode
            remove(victim)
            if parent.tagName in ("p:extLst", "p:custDataLst") and not kids(parent):
                remove(parent)
        else:
            el.removeAttribute(name)


def skip_links(listed_slides):
    def skip(part, rel):
        if rel.kind in ("comments", "customXml", "handoutMaster"):
            return True
        # A link to a slide that is not part of the show.
        return rel.kind == "slide" and not rel.external and rel.target not in listed_slides
    return skip


def master_of(deck, slide_name):
    layout = deck.pkg.related(deck.pkg.parts[slide_name], "slideLayout")
    return deck.pkg.related(layout, "slideMaster") if layout is not None else None


def scale_deck(deck, scale):
    """Resize slides, layouts, masters and what hangs off them."""
    done = set()

    def visit(part):
        if part.name in done:
            return
        done.add(part.name)
        kind = part.ctype
        if kind.endswith(("slide+xml", "slideLayout+xml", "slideMaster+xml")):
            explicit_insets(part.root, kind.endswith("slideMaster+xml"))
            scale.apply(part.root)
        elif kind.endswith("drawingml.chart+xml"):
            scale_chart(part, scale)
        elif kind.endswith("theme+xml"):
            scale.apply(part.root)
        elif "diagrams/drawing" in part.name or "diagrams/data" in part.name:
            # Coordinates inside a SmartArt are relative to its frame: no shift.
            inner = copy.copy(scale)
            inner.dx = inner.dy = 0
            inner.apply(part.root)
        for rel in part.rels:
            if not rel.external and rel.kind not in ("notesSlide", "slide", "notesMaster"):
                visit(deck.pkg.parts[rel.target])

    for _, name in deck.slides:
        visit(deck.pkg.parts[name])


def adapt_text_defaults(base, deck, scale):
    """Presentation-wide text defaults belong to the file; carry them along."""
    mine = kid(deck.root, "p:defaultTextStyle")
    if mine is not None and scale is not None:
        scale.apply(mine)
    theirs = text_levels(kid(base.root, "p:defaultTextStyle"))
    difference = {}
    for tag, level in text_levels(mine).items():
        if tag == "a:extLst":
            continue
        attrs, para, run = level_difference(level, theirs.get(tag))
        run.pop("lang", None)
        if attrs or para or run:
            difference[tag] = (attrs, para, run)
    if not difference:
        return
    for part in list(deck.pkg.parts.values()):
        if part.ctype.endswith(("slide+xml", "slideLayout+xml", "slideMaster+xml")):
            push_text_defaults(part.root, difference)


def copy_slides(base, deck):
    """Copy a deck's slides and all they use. Returns ({old sldId: rId}, masters)."""
    target, source = base.pkg, deck.pkg
    skip = skip_links({name for _, name in deck.slides})
    memo = {}
    notes_master = target.related(base.main, "notesMaster")
    own_notes_master = source.related(deck.main, "notesMaster")
    if own_notes_master is not None:
        if notes_master is None:
            name = copy_tree(source, target, own_notes_master, memo, skip)
            add_notes_master(base, name)
        else:
            memo[own_notes_master.name] = notes_master.name

    # Names first, so that links between slides resolve in any order.
    names = {}
    for _, name in deck.slides:
        names[name] = target.free_name(source.parts[name].name)
        memo[name] = names[name]
    slide_rids = {}
    for sld_id, name in deck.slides:
        part = source.parts[name]
        del memo[name]
        copy_tree(source, target, part, memo, skip, name=names[name])
        slide_rids[sld_id] = base.main.add_rel(OFFICE_REL + "slide", names[name])

    masters = []
    for _, name in deck.slides:
        master = master_of(deck, name)
        if master is not None and memo[master.name] not in masters:
            masters.append(memo[master.name])
    for part_name, dropped in memo.get("dropped", {}).items():
        remove_dropped(target.parts[part_name], dropped)
    return slide_rids, masters


def add_notes_master(base, name):
    rid = base.main.add_rel(OFFICE_REL + "notesMaster", name)
    holder = ensure(base.root, "p:notesMasterIdLst", PRESENTATION_ORDER)
    if not kids(holder):
        entry = make(base.main.dom, "p:notesMasterId")
        set_rid(entry, rid)
        holder.appendChild(entry)


def renumber_masters(base, new_masters):
    """Master and layout ids share one number space and must all differ."""
    holder = ensure(base.root, "p:sldMasterIdLst", PRESENTATION_ORDER)
    for name in new_masters:
        entry = make(base.main.dom, "p:sldMasterId")
        set_rid(entry, base.main.add_rel(OFFICE_REL + "slideMaster", name))
        holder.appendChild(entry)
    number = 2147483648
    for entry in kids(holder, "p:sldMasterId"):
        entry.setAttribute("id", str(number))
        number += 1
        master = base.pkg.parts[base.main.rel(entry.getAttribute("r:id")).target]
        for layout in find_all(master.root, "p:sldLayoutId"):
            layout.setAttribute("id", str(number))
            number += 1


def unique_creation_ids(package):
    """Slides, layouts and masters each carry an id that should not repeat."""
    used = set()
    for part in package.reachable():
        if not part.ctype.endswith(("slide+xml", "slideLayout+xml", "slideMaster+xml")):
            continue
        # Parsing is only worth it for parts that have one.
        if part._dom is None and b"creationId" not in part.data:
            continue
        for el in find_all(part.root, "p14:creationId"):
            value = el.getAttribute("val")
            while value in used:
                value = str(random.randrange(1, 4294967295))
            used.add(value)
            el.setAttribute("val", value)


def one_theme_per_master(package):
    """Some generators let the notes master share the slide master's theme. PowerPoint accepts that in a
    simple deck, but repairs a deck with several masters."""
    used = set()
    for part in package.reachable():
        if not part.ctype.endswith(("slideMaster+xml", "notesMaster+xml", "handoutMaster+xml")):
            continue
        for rel in part.rels_of("theme"):
            if rel.target in used:
                theme = package.parts[rel.target]
                copy = package.clone(theme)
                copy.rels = [Rel(r.id, r.type, r.target, r.external) for r in theme.rels]
                rel.target = copy.name
            used.add(rel.target)


def merge_embedded_fonts(base, deck):
    source = kid(deck.root, "p:embeddedFontLst")
    if source is None:
        return
    holder = ensure(base.root, "p:embeddedFontLst", PRESENTATION_ORDER)
    have = {kid(f, "p:font").getAttribute("typeface").lower() for f in kids(holder)}
    memo = {}
    for font in kids(source):
        if kid(font, "p:font").getAttribute("typeface").lower() in have:
            continue
        node = base.main.dom.importNode(font, True)
        for el, name in list(r_attributes(node)):
            rel = deck.main.rel(el.getAttribute(name))
            if rel is None:
                remove(el)
                continue
            new = copy_tree(deck.pkg, base.pkg, deck.pkg.parts[rel.target], memo)
            el.setAttribute(name, base.main.add_rel(rel.type, new))
        holder.appendChild(node)
        base.root.setAttribute("embedTrueTypeFonts", "1")


def merge_table_styles(base, deck):
    source = deck.pkg.related(deck.main, "tableStyles")
    if source is None:
        return
    target = base.pkg.related(base.main, "tableStyles")
    if target is None:
        name = copy_tree(deck.pkg, base.pkg, source, {})
        base.main.add_rel(OFFICE_REL + "tableStyles", name)
        return
    have = {s.getAttribute("styleId") for s in kids(target.root, "a:tblStyle")}
    moved = [target.root.appendChild(target.dom.importNode(s, True))
             for s in kids(source.root, "a:tblStyle") if s.getAttribute("styleId") not in have]
    if moved:
        adopt_namespaces(target.dom, source.dom, moved)


def tidy_base(base):
    """Remove lists and logs that would not survive the change in slides."""
    for el in kids(base.root, "p:custShowLst"):
        remove(el)
    # Some generators write these out of schema order.
    for el in sorted(kids(base.root), key=lambda e: PRESENTATION_ORDER.index(e.tagName)
                     if e.tagName in PRESENTATION_ORDER else len(PRESENTATION_ORDER)):
        base.root.appendChild(el)
    base.main.rels = [r for r in base.main.rels if r.kind not in ("changesInfo", "revisionInfo")]
    listed = {name for _, name in base.slides}
    skip = skip_links(listed)
    for _, name in base.slides:
        part = base.pkg.parts[name]
        dead = {r.id for r in part.rels if r.kind == "slide" and skip(part, r)}
        if dead:
            part.rels = [r for r in part.rels if r.id not in dead]
            remove_dropped(part, dead)


def write_slide_list(base, entries):
    holder = ensure(base.root, "p:sldIdLst", PRESENTATION_ORDER)
    for el in kids(holder):
        remove(el)
    for sld_id, rid in entries:
        el = make(base.main.dom, "p:sldId", id=sld_id)
        set_rid(el, rid)
        holder.appendChild(el)


def write_sections(base, sections):
    for ext in [e for e in find_all(base.root, "p:ext") if find_all(e, "p14:sectionLst")]:
        remove(ext)
    dom = base.main.dom
    ext_list = ensure(base.root, "p:extLst", PRESENTATION_ORDER)
    ext = make(dom, "p:ext", uri=SECTION_URI)
    holder = make(dom, "p14:sectionLst")
    holder.setAttribute("xmlns:p14", P14)
    used = set()
    for name, guid, members in sections:
        while not guid or guid in used:
            guid = new_guid()
        used.add(guid)
        section = make(dom, "p14:section", name=name, id=guid)
        ids = section.appendChild(make(dom, "p14:sldIdLst"))
        for member in members:
            ids.appendChild(make(dom, "p14:sldId", id=member))
        holder.appendChild(section)
    ext.appendChild(holder)
    ext_list.insertBefore(ext, ext_list.firstChild)


def merge_pptx(paths, out):
    decks = [Deck(p) for p in paths]
    base = decks[0]
    if len(decks) > 1:
        tidy_base(base)
        sections = base.sections()
        entries = [(sld, next(r.id for r in base.main.rels if r.target == name))
                   for sld, name in base.slides]
        next_slide = max([int(s) for s, _ in base.slides], default=255) + 1
        new_masters = []
        for deck in decks[1:]:
            scale = Scale(deck.size, base.size) if deck.size != base.size else None
            if scale:
                scale_deck(deck, scale)
            adapt_text_defaults(base, deck, scale)
            slide_rids, masters = copy_slides(base, deck)
            new_masters += masters
            renamed = {}
            for sld_id, _ in deck.slides:
                renamed[sld_id] = str(next_slide)
                entries.append((str(next_slide), slide_rids[sld_id]))
                next_slide += 1
            sections += [[n, g, [renamed[m] for m in members if m in renamed]]
                         for n, g, members in deck.sections()]
            merge_embedded_fonts(base, deck)
            merge_table_styles(base, deck)
        write_slide_list(base, entries)
        write_sections(base, sections)
        renumber_masters(base, new_masters)
        unique_creation_ids(base.pkg)
        one_theme_per_master(base.pkg)
    base.main.ctype = PML + "presentation.main+xml"
    base.pkg.save(out)


# ================================================================ command line

def main(argv):
    try:
        if len(argv) < 3 or argv[0] not in ("docx", "pptx"):
            raise Friendly("Usage: ooxml_merge.py docx|pptx OUT IN...")
        kind, out, inputs = argv[0], argv[1], argv[2:]
        if any(os.path.exists(out) and os.path.samefile(out, i) for i in inputs):
            raise Friendly("The merged file cannot replace one of the originals.")
        (merge_docx if kind == "docx" else merge_pptx)(inputs, out)
        print(json.dumps({"ok": True}))
        return 0
    except Friendly as error:
        print(json.dumps({"ok": False, "error": str(error)}))
    except Exception:
        traceback.print_exc()
        names = ", ".join("\u201c%s\u201d" % os.path.basename(p) for p in argv[2:]) or "these files"
        print(json.dumps({"ok": False, "error": "Could not merge %s. One of them may contain something unusual." % names}))
    return 1


if __name__ == "__main__":
    sys.exit(main(sys.argv[1:]))
