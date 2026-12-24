#!/usr/bin/env python3
"""Long-running conversion server for "Omnifolio".

Runs under LibreOffice's own bundled Python. It starts one headless soffice with a private
profile, connects to it over a pipe with UNO, and then answers JSON requests (one per line) on
stdin with JSON responses (one per line) on stdout. Everything else goes to stderr.

Requests:  {"id": 1, "cmd": "ping"}
           {"id": 2, "cmd": "load", "path": "/tmp/in.docx"}          -> {"pages": 12, "kind": "writer"}
           {"id": 3, "cmd": "export", "path": "/tmp/out.pdf", "range": "2,4-5"}      (PDF)
           {"id": 4, "cmd": "save", "path": "/tmp/out.pptx", "format": "pptx"}       (writer: docx, slides: pptx)
           {"id": 5, "cmd": "extract", "path": "/tmp/emptydir"}      (slides -> spec.json + pictures)
           {"id": 6, "cmd": "warm"}
           {"id": 7, "cmd": "close"}
Responses: {"id": 1, "ok": true, ...}  or  {"id": 1, "ok": false, "error": "..."}

When stdin closes (the app quit or crashed) the server shuts soffice down and exits.
"""
import fcntl
import json
import os
import re
import select
import signal
import subprocess
import sys
import time
import traceback
import urllib.parse
import zipfile
import zlib

import uno
from com.sun.star.awt import Size
from com.sun.star.beans import PropertyValue


def log(*parts):
    print(*parts, file=sys.stderr, flush=True)


def prop(name, value):
    p = PropertyValue()
    p.Name = name
    p.Value = value
    return p


# -- table-of-contents links ----------------------------------------------------------------------
#
# A contents page built without "use hyperlinks" is plain text: nothing to click in the PDF. Before
# exporting, every contents-looking line ("Title ..... 12") that has no link yet gets one to the matching
# heading. Doing it in the document (not by patching the PDF afterwards) keeps the export native:
# proper destinations, tagged structure, and the original page layout.

CONTENTS_LINE = re.compile(r"^(?P<title>.+?)(?:\t+|\s*[.\u2026\u00b7_]{2,}\s*|\s{2,})(?P<page>\d{1,4}|[ivxlcdm]{1,6})\s*$", re.I)


def _key(text):
    return "".join(c for c in text.lower() if c.isalnum())


NUMBERING = re.compile(r"[0-9]{1,4}|[a-z][0-9]{0,3}|[ivxl]{1,4}[0-9]{0,3}")


def _same_title(line_key, heading_key, exact_only=False):
    if len(heading_key) < 2:
        return False
    if line_key == heading_key:
        return True
    if exact_only or len(heading_key) < 3 or not line_key.endswith(heading_key):
        return False
    # a typed number in front ("2.1 Scope", "IV. Scope") against a heading whose automatic number isn't in
    # its text; "Data Scope" must not match a heading called "Scope"
    return NUMBERING.fullmatch(line_key[: -len(heading_key)]) is not None


def _has_link(paragraph):
    try:
        portions = paragraph.createEnumeration()
        while portions.hasMoreElements():
            portion = portions.nextElement()
            try:
                if portion.getPropertyValue("HyperLinkURL"):
                    return True
            except Exception:
                pass
    except Exception:
        pass
    return False


def refresh_empty_contents(doc):
    """Fills in a contents list that was saved without any entries.

    Some programs write only the instruction ("a table of contents of the Heading 1 titles") and leave
    Word to fill it in when the file is opened. Word does; LibreOffice shows what's stored, so the PDF
    would print an empty contents page. Lists that already hold entries are left exactly as saved, with
    Word's own page numbers. Returns how many lists were filled in."""
    filled = 0
    try:
        indexes = doc.getDocumentIndexes()
        count = indexes.getCount()
    except Exception:
        return 0
    for i in range(count):
        try:
            index = indexes.getByIndex(i)
            if not index.supportsService("com.sun.star.text.ContentIndex"):
                continue
            if index.getAnchor().getString().strip():
                continue
            index.update()
            index.update()    # the list changes the page count; a second pass settles the page numbers
            filled += 1
        except Exception:
            log("couldn't fill in a contents list:", traceback.format_exc())
    return filled


def link_contents(doc):
    """Returns how many contents lines were linked."""
    text = doc.getText()
    headings = []      # [position, key, bookmark name, paragraph]
    lines = []         # [position, key, paragraph]
    position = 0
    paragraphs = text.createEnumeration()
    while paragraphs.hasMoreElements():
        element = paragraphs.nextElement()
        position += 1
        if not element.supportsService("com.sun.star.text.Paragraph"):
            continue
        content = element.getString().strip()
        if not content:
            continue
        try:
            outline = int(element.getPropertyValue("OutlineLevel"))
        except Exception:
            outline = 0
        if outline > 0:
            headings.append([position, _key(content), "wtp_h%d" % len(headings), element])
        else:
            m = CONTENTS_LINE.match(content)
            if m and len(content) < 300 and position <= 600:   # a contents page is near the start
                lines.append([position, _key(m.group("title")), element])

    if not headings or not lines:
        return 0

    styles = doc.getStyleFamilies().getByName("CharacterStyles")
    plain_style = "Omnifolio Plain Link"
    if not styles.hasByName(plain_style):
        styles.insertByName(plain_style, doc.createInstance("com.sun.star.style.CharacterStyle"))

    linked = 0
    cursor = 0   # contents lines follow the order of the headings (possibly skipping some)
    bookmarked = set()
    for line_pos, line_key, paragraph in lines:
        hit = None
        for exact_only in (True, False):    # an exact title beats a numbered one
            for i in range(cursor, len(headings)):
                if headings[i][0] > line_pos and _same_title(line_key, headings[i][1], exact_only):
                    hit = i
                    break
            if hit is not None:
                break
        if hit is None:
            continue
        cursor = hit + 1
        try:
            if _has_link(paragraph):
                continue
            _, _, name, heading = headings[hit]
            if name not in bookmarked:
                bookmark = doc.createInstance("com.sun.star.text.Bookmark")
                bookmark.Name = name
                text.insertTextContent(heading.getStart(), bookmark, False)
                bookmarked.add(name)
            span = paragraph.getText().createTextCursorByRange(paragraph.getStart())
            span.gotoRange(paragraph.getEnd(), True)
            span.setPropertyValue("HyperLinkURL", "#" + name)
            # Links default to blue and underlined; a contents page should keep the look the author gave it.
            for prop_name in ("UnvisitedCharStyleName", "VisitedCharStyleName"):
                try:
                    span.setPropertyValue(prop_name, plain_style)
                except Exception:
                    pass
            linked += 1
        except Exception:
            log("skipped one contents line:", traceback.format_exc())   # never let one line stop the rest
    return linked


NOT_A_DOCUMENT = "This file doesn’t look like a document this app can open. It may be damaged or have the wrong extension."
CANNOT_OPEN = "This file couldn’t be opened. It may be damaged or password-protected."
SLIDE_EXTENSIONS = {".ppt", ".pps", ".pot", ".pptx", ".pptm", ".ppsx", ".ppsm", ".potx", ".potm", ".odp", ".otp", ".fodp"}


def check_format(path):
    """LibreOffice quietly opens anything it can't recognise as plain text, which would turn a damaged or
    mislabelled file into a garbage PDF. Only let through what really is a document, a presentation, or a
    PDF that says so in its name. Returns "pdf" for a PDF (it needs its own import filter)."""
    size = os.path.getsize(path)
    if size == 0:
        raise RuntimeError("This file is empty.")
    with open(path, "rb") as f:
        head = f.read(1024)
    if path.lower().endswith(".pdf"):
        if b"%PDF-" in head:        # some writers put a few junk bytes in front of the header
            return "pdf"
        raise RuntimeError(NOT_A_DOCUMENT)
    if head.startswith(b"PK\x03\x04"):          # docx / pptx / odt / odp and their variants are zip packages
        try:
            with zipfile.ZipFile(path) as z:
                names = set(z.namelist())
        except zipfile.BadZipFile:
            raise RuntimeError("This file looks damaged (it couldn’t be unpacked).")
        if names & {"word/document.xml", "ppt/presentation.xml", "content.xml"}:
            return ""
        raise RuntimeError(NOT_A_DOCUMENT)
    if head.startswith(b"\xd0\xcf\x11\xe0"):     # legacy .doc/.ppt, and password-protected .docx/.pptx
        return ""
    if head.lstrip(b"\xef\xbb\xbf \r\n\t").startswith(b"{\\rtf"):
        return ""
    raise RuntimeError(NOT_A_DOCUMENT)


def brings_fonts(path):
    """Whether opening this file adds fonts to LibreOffice. They stay until it restarts, and an incomplete set
    (say, Calibri without its bold) would then change how every later document looks."""
    if path.lower().endswith(".pdf"):
        return True
    try:
        with zipfile.ZipFile(path) as z:
            return any(n.lower().endswith((".odttf", ".fntdata")) or n.startswith("Fonts/") for n in z.namelist())
    except zipfile.BadZipFile:       # the old binary formats and RTF
        return False


def is_slides(doc):
    return doc.supportsService("com.sun.star.presentation.PresentationDocument")


def visible_slides(doc):
    pages = doc.getDrawPages()
    out = []
    for i in range(pages.getCount()):
        page = pages.getByIndex(i)
        try:
            if not page.getPropertyValue("Visible"):
                continue
        except Exception:
            pass
        out.append(page)
    return out


def slide_range(doc, page_range):
    """The PDF filter numbers every slide, hidden ones included; the user counts the ones they can see.
    Translates "2,4-5,8-" from the second into the first."""
    pages = doc.getDrawPages()
    numbers = [i + 1 for i in range(pages.getCount()) if _get(pages.getByIndex(i), "Visible", True)]
    if len(numbers) == pages.getCount():
        return page_range
    chosen = []
    for part in page_range.split(","):
        m = re.fullmatch(r"\s*(\d*)\s*(-?)\s*(\d*)\s*", part)
        if not m or not (m.group(1) or m.group(3)):
            return page_range
        first = int(m.group(1) or 1)
        last = int(m.group(3)) if m.group(3) else (len(numbers) if m.group(2) else first)
        step = 1 if last >= first else -1
        chosen += [numbers[n - 1] for n in range(first, last + step, step) if 0 < n <= len(numbers)]
    if not chosen:
        raise RuntimeError("Couldn’t export those pages from this document. Try all pages, or another range.")
    return ",".join(str(n) for n in chosen)


# -- slides -> flowing document -------------------------------------------------------------------
#
# "PowerPoint to Word" is not a page-by-page copy: the text flows as headings, paragraphs, bullets and
# tables, and only what can't be said in text (pictures, charts, diagrams) is rendered to a picture.

FOOTER_KINDS = ("SlideNumberShape", "DateTimeShape", "FooterShape", "HeaderShape", "NotesShape", "PageShape")
LINE_KINDS = ("LineShape", "ConnectorShape", "PolyLineShape", "OpenBezierShape", "MeasureShape")
DRAWN_KINDS = LINE_KINDS + ("CustomShape", "RectangleShape", "EllipseShape", "PolyPolygonShape",
                            "ClosedBezierShape", "TextShape")
PICTURE_DPI = 200

# PowerPoint's Symbol font stores its characters in a private range that no other font can show.
SYMBOL = dict(zip(
    "\"$\'*-@ABCDEFGHIJKLMNOPQRSTUVWXYZabcdefghijklmnopqrstuvwxyz\\^\xa3\xa5\xab\xac\xad\xae\xaf\xb0\xb1\xb3\xb4\xb5\xb6\xb7\xb8\xb9\xba\xbb\xc5\xc7\xc8\xce\xd1\xd6\xd7\xd9\xda\xdb\xde\xe5\xf2",
    "∀∃∋∗−≅ΑΒΧΔΕΦΓΗΙϑΚΛΜΝΟΠΘΡΣΤΥςΩΞΨΖαβχδεφγηιϕκλμνοπθρστυϖωξψζ∴⊥≤∞↔←↑→↓°±≥×∝∂•÷≠≡≈⊕∩∪∈∇∏√⋅∧∨⇒∑∫"))


def _get(obj, name, default=None):
    try:
        value = obj.getPropertyValue(name)
    except Exception:
        return default
    return default if value is None else value


def _kind(shape):
    return shape.getShapeType().rsplit(".", 1)[1]


def _box(shape):
    r = _get(shape, "BoundRect")
    if r is not None and r.Width > 0 and r.Height > 0:
        return (r.X, r.Y, r.Width, r.Height)
    p, z = shape.getPosition(), shape.getSize()
    return (p.X, p.Y, z.Width, z.Height)


def _has_text(shape):
    try:
        return bool(shape.getString().strip())
    except Exception:
        return False


def reading_order(items):
    """items are (box, ...). Top to bottom; things that start at about the same height go left to right."""
    rows = []
    for item in sorted(items, key=lambda i: (i[0][1], i[0][0])):
        if rows and item[0][1] - rows[-1][0] <= 600:      # within 6 mm
            rows[-1][1].append(item)
        else:
            rows.append((item[0][1], [item]))
    return [item for _, row in rows for item in sorted(row, key=lambda i: i[0][0])]


def _plain(text, font):
    symbol = "symbol" in (font or "").lower()
    out = []
    for c in text:
        if "\uf000" <= c <= "\uf0ff":
            code = chr(ord(c) - 0xf000)
            c = SYMBOL.get(code, code) if symbol else (code if code.isascii() and code.isprintable() and "dings" not in (font or "").lower() else "•")
        out.append(c)
    return "".join(out)


def text_runs(paragraph):
    runs = []
    portions = paragraph.createEnumeration()
    while portions.hasMoreElements():
        portion = portions.nextElement()
        text = portion.getString()
        if not text:
            continue
        if any("\uf000" <= c <= "\uf0ff" for c in text):      # each property read is a trip to soffice
            text = _plain(text, _get(portion, "CharFontName"))
        link = ""
        if _get(portion, "TextPortionType") == "TextField":     # slide links are fields, not a text property
            field = _get(portion, "TextField")
            if field is not None:
                link = _get(field, "URL", "")
        run = {"text": text}
        if _get(portion, "CharWeight", 100) > 100:
            run["bold"] = True
        posture = _get(portion, "CharPosture")
        if posture is not None and getattr(posture, "value", "NONE") != "NONE":
            run["italic"] = True
        if _get(portion, "CharUnderline", 0):
            run["underline"] = True
        if link and not link.startswith("#"):
            run["link"] = link
        runs.append(run)
    return runs


def paragraphs_of(text):
    """Yields (runs, list level or None, numbered?) for each paragraph that says something."""
    paragraphs = text.createEnumeration()
    while paragraphs.hasMoreElements():
        paragraph = paragraphs.nextElement()
        runs = text_runs(paragraph)
        if not "".join(r["text"] for r in runs).strip():
            continue
        level, ordered = _get(paragraph, "NumberingLevel", -1), False
        rules = _get(paragraph, "NumberingRules")
        bulleted = False
        if rules is not None and level >= 0 and _get(paragraph, "NumberingIsNumber", True):
            try:
                rule = {p.Name: p.Value for p in rules.getByIndex(level)}
                number_type = rule.get("NumberingType", 5)
                ordered = number_type not in (5, 6, 8)          # 5 none, 6 bullet character, 8 picture
                bulleted = ordered or number_type == 8 or (number_type == 6 and str(rule.get("BulletChar", "•")).strip("\x00 ") != "")
            except Exception:
                pass
        yield runs, (level if bulleted else None), ordered


class SlideReader:
    """Turns one slide into the blocks of a flowing document."""

    def __init__(self, page, render):
        self.render = render                   # render(source, box) -> image block, or None
        self.width = page.getPropertyValue("Width")
        self.height = page.getPropertyValue("Height")
        self.shapes = [page.getByIndex(i) for i in range(page.getCount())]

    def blocks(self):
        titles, items = [], []
        for shape in self.shapes:
            try:
                kind = _kind(shape)
                if kind in FOOTER_KINDS or _get(shape, "IsEmptyPresentationObject", False) or self._off_slide(shape):
                    continue
                if kind == "TitleTextShape":
                    titles.append(shape)
                else:
                    items.append((_box(shape), kind, shape))
            except Exception:
                log("skipped a shape:", traceback.format_exc())
        out = []
        for shape in titles:
            try:
                runs = []
                for paragraph, _, _ in paragraphs_of(shape):
                    runs += ([{"text": "\n"}] if runs else []) + paragraph
                if runs:
                    out.append({"type": "heading", "level": 1, "runs": runs})
            except Exception:
                log("skipped a title:", traceback.format_exc())
        # A picture stretched over the whole slide, behind text, is its background rather than its content.
        if titles or any(_has_text(shape) for _, _, shape in items):
            items = [i for i in items if not (i[1] == "GraphicObjectShape" and not _has_text(i[2]) and self._covers_slide(i[0]))]
        diagrams = self._diagrams(items)
        taken = {id(member) for _, members in diagrams for member in members}
        items = [i for i in items if id(i) not in taken] + [(box, "Diagram", members) for box, members in diagrams]
        for box, kind, shape in reading_order(items):
            try:
                out += self._one(box, kind, shape)
            except Exception:
                log("skipped a %s:" % kind, traceback.format_exc())
        return out

    def _covers_slide(self, box):
        x, y, w, h = box
        return (x <= 0.02 * self.width and y <= 0.02 * self.height
                and x + w >= 0.98 * self.width and y + h >= 0.98 * self.height)

    def _off_slide(self, shape):
        x, y, w, h = _box(shape)
        return x >= self.width or y >= self.height or x + w <= 0 or y + h <= 0

    def _diagrams(self, items):
        """Arrows drawn between loose shapes make a diagram, which only means something as a picture.
        Returns [(box, members)]."""
        def arrow(item):
            _, kind, shape = item
            if kind not in LINE_KINDS:
                return False
            return bool(_get(shape, "LineStartName", "") or _get(shape, "LineEndName", "")
                        or _get(shape, "StartShape") or _get(shape, "EndShape"))

        def touches(a, b):
            gap = 500
            return (a[0] <= b[0] + b[2] + gap and b[0] <= a[0] + a[2] + gap and
                    a[1] <= b[1] + b[3] + gap and b[1] <= a[1] + a[3] + gap)

        loose = [i for i in items if i[1] in DRAWN_KINDS and i[0][2] * i[0][3] < 0.5 * self.width * self.height]
        found = []
        for start in [i for i in loose if arrow(i)]:
            if start not in loose:
                continue
            loose.remove(start)
            members, queue = [start], [start]
            while queue:
                box = queue.pop()[0]
                for other in [o for o in loose if touches(box, o[0])]:
                    loose.remove(other)
                    members.append(other)
                    queue.append(other)
            if sum(1 for m in members if m[1] not in LINE_KINDS) >= 2:
                x = min(m[0][0] for m in members)
                y = min(m[0][1] for m in members)
                found.append(((x, y, max(m[0][0] + m[0][2] for m in members) - x,
                               max(m[0][1] + m[0][3] for m in members) - y), members))
        return found

    def _one(self, box, kind, shape):
        if kind == "Diagram":
            picture = self.render([m[2] for m in shape], box)
            texts = []
            for _, _, member in reading_order(shape):
                texts += self._text(member)
            return ([picture] if picture else []) + texts
        if kind == "GroupShape":
            tiny = box[2] < 800 and box[3] < 800
            picture = None if tiny else self.render(shape, box)
            return ([picture] if picture else []) + self._group_text(shape)
        if kind == "TableShape":
            return self._table(shape)
        if kind in ("OLE2Shape", "ChartShape", "CalcShape", "OLEShape", "GraphicObjectShape", "MediaShape"):
            picture = self.render(shape, box)
            return ([picture] if picture else []) + self._text(shape)
        if _has_text(shape):
            text = shape.getString().strip()
            if text.isdigit() and len(text) <= 4 and box[1] > 0.88 * self.height:
                return []                                   # a hand-made page number
            return self._text(shape)
        fill = _get(shape, "FillStyle")
        if getattr(fill, "value", "") == "BITMAP":            # a picture used as a shape's fill
            picture = self.render(shape, box)
            return [picture] if picture else []
        return []                                           # decoration

    def _text(self, shape):
        out = []
        if not _has_text(shape):
            return out
        for runs, level, ordered in paragraphs_of(shape):
            if level is None:
                out.append({"type": "paragraph", "runs": runs})
            else:
                out.append({"type": "bullet", "level": level, "ordered": ordered, "runs": runs})
        return out

    def _group_text(self, group):
        children = []
        for i in range(group.getCount()):
            try:
                child = group.getByIndex(i)
                children.append((_box(child), _kind(child), child))
            except Exception:
                log("skipped a grouped shape:", traceback.format_exc())
        out = []
        for _, kind, child in reading_order(children):
            try:
                if kind == "GroupShape":
                    out += self._group_text(child)
                elif kind == "TableShape":
                    out += self._table(child)
                else:
                    out += self._text(child)
            except Exception:
                log("skipped grouped text:", traceback.format_exc())
        return out

    def _table(self, shape):
        model = shape.getPropertyValue("Model")
        rows = []
        for r in range(model.getRows().getCount()):
            row = []
            for c in range(model.getColumns().getCount()):
                runs = []
                try:
                    cell = model.getCellByPosition(c, r)
                    cell.getString()      # without this first, a cell can enumerate as empty
                    for paragraph, _, _ in paragraphs_of(cell):
                        runs += ([{"text": "\n"}] if runs else []) + paragraph
                except Exception:
                    log("skipped a table cell:", traceback.format_exc())
                row.append(runs)
            rows.append(row)
        return [{"type": "table", "header": True, "rows": rows}] if rows else []


def keep_chart_shapes(doc):
    """LibreOffice draws a chart at its default size of 16 x 9 cm until told otherwise, and then stretches the
    drawing over the space the chart has in the document: circles become ovals and letters get wide. Give each
    chart its real size. Returns how many charts there are."""
    objects = doc.getEmbeddedObjects()
    charts = []
    for name in objects.getElementNames():
        frame = objects.getByName(name)
        size = frame.Size                          # read before the chart is woken
        chart = frame.getEmbeddedObject()
        if chart is not None and chart.supportsService("com.sun.star.chart2.ChartDocument"):
            charts.append((chart, size.Width - frame.LeftBorderDistance - frame.RightBorderDistance,
                           size.Height - frame.TopBorderDistance - frame.BottomBorderDistance))
    for chart, width, height in charts:            # only once all are awake: waking one can reset another
        if width > 0 and height > 0:
            chart.setVisualAreaSize(1, Size(width, height))
    return len(charts)


# -- selectable text in charts ---------------------------------------------------------------------------
#
# In a tagged PDF, LibreOffice marks a chart or drawing as one Figure. Its words are real text, but Preview (and
# everything else that uses Apple's PDF reader) treats a Figure as a picture, so they can't be selected, copied or
# searched. A Figure with words in it is therefore marked as a Div instead, which keeps its description for screen
# readers. Real pictures stay Figures. The new mark is as long as the old one, so nothing else in the file moves.

CHARTS_AWAKE = 2000
FIGURE, DIV = b"/S/Figure", b"/S/Div   "


def free_figure_text(path):
    """Returns how many figures had words in them."""
    with open(path, "rb") as f:
        data = f.read()
    if FIGURE not in data:
        return 0
    starts = {int(m.group(1)): m.end() for m in re.finditer(rb"(?:^|\n)(\d+) 0 obj\n", data)}

    def stream(number):
        end = data.index(b"endobj", starts[number])
        begin = data.index(b"stream", starts[number], end)
        return zlib.decompressobj().decompress(data[data.index(b"\n", begin) + 1:])

    forms = {}

    def has_words(content, depth=0):
        if re.search(rb"\bBT\b", content):
            return True
        for name in re.findall(rb"/(\w+) Do\b", content):           # see-through parts are drawn as separate forms
            if name not in forms:
                forms[name] = False
                found = re.search(rb"/" + name + rb" (\d+) 0 R", data)
                number = int(found.group(1)) if found else None
                if number in starts and b"/Subtype/Form" in data[starts[number]:starts[number] + 400] and depth < 4:
                    forms[name] = has_words(stream(number), depth + 1)
            if forms[name]:
                return True
        return False

    wordy = set()                                                   # (page object, marked content number)
    for page, start in starts.items():
        if not data.startswith(b"<</Type/Page/", start):
            continue
        found = re.search(rb"/Contents (\d+) 0 R", data[start:data.index(b"endobj", start)])
        if found:
            for mark, content in re.findall(rb"/Figure<</MCID (\d+)>>BDC(.*?)EMC", stream(int(found.group(1))), re.S):
                if has_words(content):
                    wordy.add((page, int(mark)))
    changes = []
    position = data.find(FIGURE)
    while wordy and position >= 0:
        element = data[position:data.index(b"endobj", position)]
        page, kids = re.search(rb"/Pg (\d+) 0 R", element), re.search(rb"/K\s*\[([\d ]*)\]", element)
        if page and kids and any((int(page.group(1)), int(k)) in wordy for k in kids.group(1).split()):
            changes.append(position)
        position = data.find(FIGURE, position + 1)
    if changes:
        with open(path, "r+b") as f:
            for position in changes:
                f.seek(position)
                f.write(DIV)
    return len(changes)


class Server:
    def __init__(self, soffice, profile):
        self.soffice = soffice
        self.profile = profile
        self.proc = None
        self.desktop = None
        self.ctx = None
        self.doc = None
        self.name = None
        self.filled = 0           # contents lists filled in while loading the current document
        self.keep_warm = False    # the app asked for warm: redo it after each recycle
        self.generation = 0       # which soffice process this is (the engine is replaced every few documents)
        self.jobs = 0             # documents converted by this soffice process
        self.weight = 0           # pages loaded by this soffice process
        self.foreign_fonts = False   # this soffice process has picked up fonts from a document
        self.pipe = None

    # -- soffice lifecycle ---------------------------------------------------------------

    def start(self):
        os.makedirs(self.profile, exist_ok=True)
        self._lock_profile()
        pid_file = os.path.join(self.profile, "engine.pid")
        self._kill_stale(pid_file)
        self._launch()

    def _launch(self):
        self.pipe = "omnifolio_%d_%d" % (os.getpid(), self.generation)
        pid_file = os.path.join(self.profile, "engine.pid")
        profile_url = "file://" + urllib.parse.quote(self.profile)
        self.proc = subprocess.Popen(
            [
                self.soffice,
                "-env:UserInstallation=" + profile_url,
                "--headless", "--invisible", "--nologo", "--norestore", "--nodefault",
                "--nolockcheck", "--nofirststartwizard",
                "--accept=pipe,name=%s;urp;StarOffice.ComponentContext" % self.pipe,
            ],
            stdin=subprocess.DEVNULL, stdout=subprocess.DEVNULL, stderr=subprocess.DEVNULL,
        )
        with open(pid_file, "w") as f:
            f.write(str(self.proc.pid))
        self._connect()

    def _lock_profile(self):
        """Two copies of the app must not share one LibreOffice profile: the second takes its own."""
        self._lock = open(os.path.join(self.profile, ".wtp.lock"), "w")
        try:
            fcntl.flock(self._lock, fcntl.LOCK_EX | fcntl.LOCK_NB)
        except OSError:
            self.profile = "%s-%d" % (self.profile, os.getpid())
            os.makedirs(self.profile, exist_ok=True)
            self._lock = open(os.path.join(self.profile, ".wtp.lock"), "w")
            fcntl.flock(self._lock, fcntl.LOCK_EX | fcntl.LOCK_NB)

    @staticmethod
    def _kill_stale(pid_file):
        """A previous server killed hard may have left its soffice running. Only an orphan (parent: launchd)
        is killed; one whose parent is alive belongs to another running copy of the app."""
        try:
            with open(pid_file) as f:
                pid = int(f.read().strip())
            out = subprocess.run(["ps", "-p", str(pid), "-o", "ppid=,command="], capture_output=True, text=True).stdout.split(None, 1)
            if len(out) == 2 and out[0] == "1" and "soffice" in out[1]:
                os.kill(pid, signal.SIGKILL)
                time.sleep(0.3)
        except Exception:
            pass

    def _connect(self):
        local = uno.getComponentContext()
        resolver = local.ServiceManager.createInstanceWithContext("com.sun.star.bridge.UnoUrlResolver", local)
        url = "uno:pipe,name=%s;urp;StarOffice.ComponentContext" % self.pipe
        deadline = time.time() + 120
        last = None
        while time.time() < deadline:
            if self.proc.poll() is not None:
                raise RuntimeError("soffice exited early (code %s)" % self.proc.returncode)
            try:
                ctx = resolver.resolve(url)
                self.ctx = ctx
                self.desktop = ctx.ServiceManager.createInstanceWithContext("com.sun.star.frame.Desktop", ctx)
                self._keep_charts_awake()
                return
            except Exception as e:  # not listening yet
                last = e
                time.sleep(0.15)
        raise RuntimeError("couldn't connect to soffice: %s" % last)

    def _keep_charts_awake(self):
        """By default only 20 charts stay loaded; the others are dropped and lose the size we gave them."""
        try:
            provider = self.ctx.ServiceManager.createInstanceWithContext(
                "com.sun.star.configuration.ConfigurationProvider", self.ctx)
            for part in ("Writer", "DrawingEngine"):
                node = provider.createInstanceWithArguments(
                    "com.sun.star.configuration.ConfigurationUpdateAccess",
                    (prop("nodepath", "/org.openoffice.Office.Common/Cache/" + part),))
                if node.OLE_Objects != CHARTS_AWAKE:
                    node.OLE_Objects = CHARTS_AWAKE
                    node.commitChanges()
        except Exception:
            log("chart cache unchanged:", traceback.format_exc())

    def _terminate_soffice(self):
        if self.proc is None:
            return
        try:
            self.proc.terminate()
            self.proc.wait(timeout=2)
        except Exception:
            try:
                self.proc.kill()
                self.proc.wait(timeout=3)
            except Exception:
                pass

    def stop(self):
        self.doc = None
        self._terminate_soffice()

    def recycle(self):
        """Replaces the soffice process. Documents are never closed (closing a document that holds pictures
        can wedge LibreOffice for many seconds); they're dropped along with the process instead, which
        also keeps memory bounded. Called while the app has nothing waiting."""
        log("recycling soffice after %d documents" % self.jobs)
        self.doc = None
        self._terminate_soffice()
        self.generation += 1
        self.jobs = 0
        self.weight = 0
        self.foreign_fonts = False
        self._launch()

    # -- commands ------------------------------------------------------------------------

    def _open(self, path, filter_name=None):
        args = [
            prop("Hidden", True),
            prop("ReadOnly", True),
            prop("MacroExecutionMode", 0),   # never run macros
            prop("UpdateDocMode", 0),        # don't refresh linked content
        ]
        if filter_name:
            args.append(prop("FilterName", filter_name))
        try:
            doc = self.desktop.loadComponentFromURL(uno.systemPathToFileUrl(path), "_blank", 0, tuple(args))
        except Exception as e:
            raise RuntimeError(CANNOT_OPEN) from e
        if doc is None:
            raise RuntimeError(CANNOT_OPEN)
        return doc

    def load(self, path, name=None):
        self.doc = None           # the previous document stays open until the next recycle, on purpose
        pdf = check_format(path) == "pdf"
        if self.foreign_fonts:    # normally done already, right after the document that brought them
            self.recycle()
        self.foreign_fonts = brings_fonts(path)
        doc = self._open(path, "impress_pdf_import" if pdf else None)
        slides = is_slides(doc)
        if not slides:
            # e.g. a spreadsheet with a .odt name, or junk with a .ppt name that opened as plain text
            if not doc.supportsService("com.sun.star.text.TextDocument") \
                    or os.path.splitext(path)[1].lower() in SLIDE_EXTENSIONS:
                raise RuntimeError(NOT_A_DOCUMENT)
        if name:
            try:   # the PDF's title shouldn't be our temporary file name
                props = doc.getDocumentProperties()
                if not props.Title.strip():
                    props.Title = name
            except Exception:
                pass
        self.filled = 0
        if not slides:
            try:
                keep_chart_shapes(doc)
            except Exception:
                log("chart shapes skipped:", traceback.format_exc())
            try:     # before counting pages: a filled-in list makes the document longer
                self.filled = refresh_empty_contents(doc)
            except Exception:
                log("contents refresh skipped:", traceback.format_exc())
        pages = len(visible_slides(doc)) if slides else self._page_count(doc)
        self.jobs += 1
        self.weight += pages
        if slides and pages == 0:
            raise RuntimeError("This presentation has no slides to convert (they may all be hidden).")
        self.doc = doc
        self.name = name
        return {"pages": pages, "kind": "impress" if slides else "writer"}

    @staticmethod
    def _page_count(doc):
        try:
            return int(doc.getCurrentController().getPropertyValue("PageCount"))
        except Exception:
            pass
        cur = doc.getCurrentController().getViewCursor()
        cur.jumpToLastPage()
        count = cur.getPage()
        cur.jumpToFirstPage()
        return int(count)

    def _loaded(self):
        if self.doc is None:
            raise RuntimeError("No document is loaded")
        return self.doc

    def export(self, path, page_range):
        doc = self._loaded()
        slides = is_slides(doc)
        linked = 0
        if not slides:
            try:
                linked = link_contents(doc)
            except Exception:
                log("contents linking skipped:", traceback.format_exc())
        data = [
            prop("UseTaggedPDF", True),
            prop("ExportBookmarks", True),
            prop("ExportBookmarksToPDFDestination", True),
            prop("ConvertOOoTargetToPDFTarget", True),
            prop("ExportLinksRelativeFsys", False),
            prop("ExportNotes", False),
            prop("ReduceImageResolution", True),
            prop("MaxImageResolution", 300),
            prop("UseLosslessCompression", False),
            prop("Quality", 90),
            prop("DisplayPDFDocumentTitle", True),
        ]
        if slides:
            data += [prop("ExportNotesPages", False), prop("ExportHiddenSlides", False)]
        if page_range and slides:
            page_range = slide_range(doc, page_range)
        if page_range:
            data.append(prop("PageRange", page_range))
        filter_data = uno.Any("[]com.sun.star.beans.PropertyValue", tuple(data))
        try:
            doc.storeToURL(
                uno.systemPathToFileUrl(path),
                (prop("FilterName", "impress_pdf_Export" if slides else "writer_pdf_Export"),
                 prop("FilterData", filter_data)),
            )
        except Exception:
            if page_range:
                # e.g. page numbering that restarts makes the engine's page count differ from the PDF's
                raise RuntimeError("Couldn’t export those pages from this document. Try all pages, or another range.")
            raise
        try:
            free_figure_text(path)
        except Exception:
            log("chart text skipped:", traceback.format_exc())
        return {"linked": linked, "filled": self.filled}

    def save(self, path, fmt):
        doc = self._loaded()
        slides = is_slides(doc)
        if fmt != ("pptx" if slides else "docx"):
            raise RuntimeError("This file can’t be saved as %s directly." % fmt)
        name = "Impress MS PowerPoint 2007 XML" if slides else "MS Word 2007 XML"
        try:
            doc.storeToURL(uno.systemPathToFileUrl(path), (prop("FilterName", name),))
        except Exception as e:
            raise RuntimeError("Couldn’t save this file as %s." % fmt) from e
        return {}

    def extract(self, folder):
        doc = self._loaded()
        if not is_slides(doc):
            raise RuntimeError("Only presentations can be read slide by slide.")
        exporter = self.ctx.ServiceManager.createInstanceWithContext("com.sun.star.drawing.GraphicExportFilter", self.ctx)
        count = [0]

        def render(source, box):
            count[0] += 1
            path = os.path.join(folder, "picture%d.png" % count[0])
            try:
                if isinstance(source, list):
                    group = self.ctx.ServiceManager.createInstanceWithContext("com.sun.star.drawing.ShapeCollection", self.ctx)
                    for shape in source:
                        group.add(shape)
                    source = group
                self._picture(exporter, source, box, path)
            except Exception:
                log("couldn't render a picture:", traceback.format_exc())
                return None
            return {"type": "image", "path": path, "alt": "Picture from the slide",
                    "width_pt": round(box[2] * 72 / 2540, 1), "height_pt": round(box[3] * 72 / 2540, 1)}

        blocks = []
        for number, page in enumerate(visible_slides(doc), 1):
            try:
                blocks += SlideReader(page, render).blocks()
            except Exception:
                log("couldn't read slide %d:" % number, traceback.format_exc())
        title = self.name or ""
        try:
            title = doc.getDocumentProperties().Title.strip() or title
        except Exception:
            pass
        with open(os.path.join(folder, "spec.json"), "w", encoding="utf-8") as f:
            json.dump({"title": title, "blocks": blocks}, f, ensure_ascii=False)
        return {"blocks": len(blocks)}

    @staticmethod
    def _picture(exporter, source, box, path):
        dpi = min(PICTURE_DPI, 4000 * 2540 / max(box[2], box[3], 1))     # no side above 4000 pixels
        size = uno.Any("[]com.sun.star.beans.PropertyValue", (
            prop("PixelWidth", max(1, round(box[2] * dpi / 2540))),
            prop("PixelHeight", max(1, round(box[3] * dpi / 2540))),
        ))
        exporter.setSourceDocument(source)
        args = (prop("MediaType", "image/png"), prop("URL", uno.systemPathToFileUrl(path)), prop("FilterData", size))
        if not uno.invoke(exporter, "filter", (uno.Any("[]com.sun.star.beans.PropertyValue", args),)) \
                or not os.path.getsize(path):
            raise RuntimeError("nothing was drawn")

    def warm(self):
        """The first presentation a fresh engine handles also loads Impress and the PowerPoint filters. Do
        that ahead of time on a tiny deck of our own. The loaded document (self.doc) is left alone, and
        this doesn't count as a job."""
        self.keep_warm = True
        folder = os.path.join(self.profile, "warm")
        os.makedirs(folder, exist_ok=True)
        deck = os.path.join(folder, "warm.pptx")
        if not os.path.exists(deck):
            doc = self.desktop.loadComponentFromURL("private:factory/simpress", "_blank", 0, (prop("Hidden", True),))
            page = doc.getDrawPages().getByIndex(0)
            for service in ("com.sun.star.drawing.TextShape", "com.sun.star.drawing.TableShape"):
                shape = doc.createInstance(service)
                page.add(shape)
                size = shape.getSize()
                size.Width, size.Height = 10000, 3000
                shape.setSize(size)
                if service.endswith("TextShape"):
                    shape.setString("Warm-up")
            doc.storeToURL(uno.systemPathToFileUrl(deck), (prop("FilterName", "Impress MS PowerPoint 2007 XML"),))
        doc = self._open(deck)        # like every other document: never closed, dropped at the next recycle
        doc.storeToURL(uno.systemPathToFileUrl(os.path.join(folder, "warm.pdf")),
                       (prop("FilterName", "impress_pdf_Export"),))
        return {}

    def handle(self, req):
        cmd = req.get("cmd")
        if cmd == "ping":
            return {"soffice": self.proc.pid if self.proc is not None else None}
        if cmd == "load":
            return self.load(req["path"], req.get("name"))
        if cmd == "export":
            return self.export(req["path"], req.get("range") or "")
        if cmd == "save":
            return self.save(req["path"], req.get("format"))
        if cmd == "extract":
            return self.extract(req["path"])
        if cmd == "warm":
            return self.warm()
        if cmd == "close":
            self.doc = None
            return {}
        raise RuntimeError("Unknown command: %s" % cmd)


class LineReader:
    """Reads request lines from a file descriptor and can say whether another request is already waiting."""

    def __init__(self, fd):
        self.fd = fd
        self.buffer = b""
        self.eof = False

    def ready(self):
        return b"\n" in self.buffer or bool(select.select([self.fd], [], [], 0)[0])

    def next(self):
        while b"\n" not in self.buffer:
            chunk = os.read(self.fd, 65536)
            if not chunk:
                self.eof = True
                return None
            self.buffer += chunk
        line, self.buffer = self.buffer.split(b"\n", 1)
        return line.decode("utf-8", "replace")


def main():
    if len(sys.argv) != 3:
        log("usage: lo_server.py <soffice> <profile-dir>")
        return 2

    # Keep stdout clean for the protocol.
    out = os.fdopen(os.dup(1), "w", buffering=1)
    os.dup2(2, 1)

    def reply(obj):
        out.write(json.dumps(obj, ensure_ascii=False) + "\n")
        out.flush()

    server = Server(sys.argv[1], sys.argv[2])
    signal.signal(signal.SIGTERM, lambda *_: (server.stop(), os._exit(0)))
    try:
        server.start()
    except Exception as e:
        log("start failed:", e)
        reply({"id": 0, "ok": False, "error": "Couldn’t start the conversion engine: %s" % e})
        server.stop()
        return 1

    lines = LineReader(0)
    while True:
        line = lines.next()
        if line is None:
            break
        line = line.strip()
        if not line:
            continue
        try:
            req = json.loads(line)
        except ValueError:
            continue
        try:
            result = server.handle(req)
            reply({"id": req.get("id"), "ok": True, **result})
            if req.get("cmd") in ("export", "save", "extract"):
                # Swap in a fresh engine every few documents, in a quiet moment (or when it can't wait longer).
                # After a document with its own fonts it can't wait at all.
                if server.foreign_fonts or (server.jobs >= 5 or server.weight >= 400) and \
                        (not lines.ready() or server.jobs >= 25 or server.weight >= 2000):
                    try:
                        server.recycle()
                        if server.keep_warm and not lines.ready():
                            try:
                                server.warm()
                            except Exception:
                                log("warm-up skipped:", traceback.format_exc())
                    except Exception:
                        log(traceback.format_exc())
                        os._exit(3)
        except Exception as e:
            log(traceback.format_exc())
            try:
                server.proc.wait(timeout=1)   # a just-killed soffice may not have been reaped yet
            except Exception:
                pass
            if server.proc is not None and server.proc.poll() is not None:
                # LibreOffice itself died: say nothing and exit, so the app sees a crash and starts a fresh
                # engine, instead of blaming the document.
                log("soffice exited with code", server.proc.returncode)
                os._exit(3)
            reply({"id": req.get("id"), "ok": False, "error": str(e)})

    server.stop()   # stdin closed: the app went away
    return 0


if __name__ == "__main__":
    sys.exit(main())
