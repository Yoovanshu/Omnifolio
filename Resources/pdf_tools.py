"""Lossless PDF joiner and overlay tool (stdlib only, runs under LibreOffice's Python).

    pdf_tools.py merge   SPEC OUT    {"title":s,"files":[{"path":abs,"title":s}]}
    pdf_tools.py overlay SPEC OUT    {"pdf":abs,"overlay":abs,"pages":[3,7]}

Objects are copied, not re-rendered: stream bytes go through untouched, so pages look exactly as before.
The last line printed is {"ok":true} or {"ok":false,"error":...[,"code":"unsupported"]}.

For `overlay`, page i of the overlay file is authored in the *displayed* space of the i-th listed page
(its crop box after /Rotate, origin bottom-left); this tool maps it back into the page's own coordinates.
"""
import hashlib
import json
import mmap
import os
import re
import sys
import zlib


class Unsupported(Exception):
    pass


# ---------------------------------------------------------------- object model

class Name(str):
    __slots__ = ()


class Str(bytes):
    """A PDF string: the value is the decoded bytes, `raw` the original token (written back unchanged)."""
    raw = None


class Real(float):
    raw = None


class Ref:
    __slots__ = ("num", "gen")

    def __init__(self, num, gen=0):
        self.num, self.gen = num, gen

    def __eq__(self, other):
        return isinstance(other, Ref) and other.num == self.num and other.gen == self.gen

    def __hash__(self):
        return hash((self.num, self.gen))


class Stream:
    __slots__ = ("dict", "data")

    def __init__(self, d, data):
        self.dict, self.data = d, data


def pstr(value):
    s = Str(value)
    s.raw = b"<" + value.hex().encode() + b">"
    return s


def text_string(text):
    try:
        data = text.encode("ascii")
    except UnicodeEncodeError:
        data = b"\xfe\xff" + text.encode("utf-16-be", "replace")
    return pstr(data)


# ---------------------------------------------------------------- parser

SKIP = re.compile(rb"(?:[\x00\t\n\x0c\r ]+|%[^\r\n]*)*")
TOKEN = re.compile(rb"[^\x00\t\n\x0c\r ()<>\[\]{}/%]+")
REF = re.compile(rb"(\d+)[\x00\t\n\x0c\r ]+(\d+)[\x00\t\n\x0c\r ]+R(?![^\x00\t\n\x0c\r ()<>\[\]{}/%])")
NAME_ESC = re.compile(r"#([0-9A-Fa-f]{2})")
STR_SPECIAL = re.compile(rb"[()\\]")
ESCAPES = {b"n": b"\n", b"r": b"\r", b"t": b"\t", b"b": b"\b", b"f": b"\x0c"}


def unescape(body):
    def sub(m):
        e = m.group(1)
        if e[:1] in b"01234567":
            return bytes([int(e, 8) & 255])
        if e in (b"\r\n", b"\r", b"\n"):
            return b""
        return ESCAPES.get(e, e)
    return re.sub(rb"\\([0-7]{1,3}|\r\n|.)", sub, body, flags=re.S)


def parse(buf, pos, depth=0):
    """Returns (object, end)."""
    if depth > 200:
        raise ValueError("nested too deeply")
    pos = SKIP.match(buf, pos).end()
    c = buf[pos:pos + 1]
    if c == b"/":
        m = TOKEN.match(buf, pos + 1)
        if not m:
            return Name(""), pos + 1
        name = m.group().decode("latin-1")
        if "#" in name:
            name = NAME_ESC.sub(lambda x: chr(int(x.group(1), 16)), name)
        return Name(name), m.end()
    if c == b"<":
        if buf[pos + 1:pos + 2] == b"<":
            d, pos = {}, pos + 2
            while True:
                pos = SKIP.match(buf, pos).end()
                if buf[pos:pos + 2] == b">>":
                    return d, pos + 2
                key, pos = parse(buf, pos, depth + 1)
                if not isinstance(key, Name):
                    raise ValueError("bad dictionary key")
                pos = SKIP.match(buf, pos).end()
                if buf[pos:pos + 2] == b">>":
                    return d, pos + 2
                d[key], pos = parse(buf, pos, depth + 1)
        end = buf.find(b">", pos)
        if end < 0:
            raise ValueError("unterminated hex string")
        digits = re.sub(rb"[^0-9A-Fa-f]", b"", buf[pos + 1:end])
        s = Str(bytes.fromhex((digits + b"0" * (len(digits) % 2)).decode()))
        s.raw = bytes(buf[pos:end + 1])
        return s, end + 1
    if c == b"[":
        items, pos = [], pos + 1
        while True:
            pos = SKIP.match(buf, pos).end()
            if buf[pos:pos + 1] == b"]":
                return items, pos + 1
            if pos >= len(buf):
                raise ValueError("unterminated array")
            item, pos = parse(buf, pos, depth + 1)
            items.append(item)
    if c == b"(":
        level, i = 1, pos + 1
        while level:
            m = STR_SPECIAL.search(buf, i)
            if not m:
                raise ValueError("unterminated string")
            t = m.group()
            i = m.end()
            if t == b"\\":
                i += 1
            elif t == b"(":
                level += 1
            else:
                level -= 1
        raw = bytes(buf[pos:i])
        s = Str(unescape(raw[1:-1]))
        s.raw = raw
        return s, i
    if c.isdigit():
        m = REF.match(buf, pos)
        if m:
            return Ref(int(m.group(1)), int(m.group(2))), m.end()
    m = TOKEN.match(buf, pos)
    if not m:
        raise ValueError("unexpected character at %d" % pos)
    t = m.group()
    if t == b"true":
        return True, m.end()
    if t == b"false":
        return False, m.end()
    if t == b"null":
        return None, m.end()
    try:
        return int(t), m.end()
    except ValueError:
        pass
    try:
        r = Real(t)
        r.raw = t
        return r, m.end()
    except ValueError:
        raise ValueError("unknown keyword %r" % t[:20])


def png_unpredict(data, colors, bpc, columns):
    bpp = max(1, colors * bpc // 8)
    row = (colors * bpc * columns + 7) // 8
    out, prev = bytearray(), bytearray(row)
    for start in range(0, len(data), row + 1):
        kind = data[start]
        line = bytearray(data[start + 1:start + 1 + row])
        line.extend(bytes(row - len(line)))
        if kind == 1:
            for i in range(bpp, row):
                line[i] = (line[i] + line[i - bpp]) & 255
        elif kind == 2:
            line = bytearray((a + b) & 255 for a, b in zip(line, prev))
        elif kind == 3:
            for i in range(row):
                left = line[i - bpp] if i >= bpp else 0
                line[i] = (line[i] + ((left + prev[i]) >> 1)) & 255
        elif kind == 4:
            for i in range(row):
                a = line[i - bpp] if i >= bpp else 0
                b = prev[i]
                c = prev[i - bpp] if i >= bpp else 0
                p = a + b - c
                pa, pb, pc = abs(p - a), abs(p - b), abs(p - c)
                line[i] = (line[i] + (a if pa <= pb and pa <= pc else b if pb <= pc else c)) & 255
        out += line
        prev = line
    return bytes(out)


class Document:
    def __init__(self, path):
        with open(path, "rb") as f:
            try:
                self.buf = mmap.mmap(f.fileno(), 0, access=mmap.ACCESS_READ)
            except ValueError:
                raise Unsupported("empty file")
        head = self.buf.find(b"%PDF-", 0, 4096)
        if head < 0:
            raise Unsupported("not a PDF")
        self.base = head
        self.version = bytes(self.buf[head + 5:head + 8]).decode("latin-1")
        self.cache, self.entries, self.trailer, self.streams = {}, {}, {}, {}
        try:
            self.read_xref()
            if "Encrypt" in self.trailer:
                raise Unsupported("encrypted")
            self.catalog = self.resolve(self.trailer.get("Root"))
            if not isinstance(self.catalog, dict) or not isinstance(self.resolve(self.catalog.get("Pages")), dict):
                raise ValueError("no catalog")
            self.pages = self.collect_pages()
        except Unsupported:
            raise
        except Exception as e:
            log("rebuilding the cross-reference table of %s: %s" % (os.path.basename(path), e))
            self.rebuild()
        if not self.pages:
            raise Unsupported("no pages")

    # ---- cross reference

    def read_xref(self):
        at = self.buf.rfind(b"startxref")
        if at < 0:
            raise ValueError("no startxref")
        offset = int(TOKEN.match(self.buf, SKIP.match(self.buf, at + 9).end()).group())
        queue, seen = [offset], set()
        while queue:
            offset = queue.pop(0)
            if offset in seen:
                continue
            seen.add(offset)
            pos = SKIP.match(self.buf, offset + self.base).end()
            if self.buf[pos:pos + 4] == b"xref":
                trailer = self.read_table(pos + 4)
                # A hybrid file's stream comes before older sections.
                for key in ("XRefStm", "Prev"):
                    if isinstance(trailer.get(key), int):
                        queue.append(trailer[key])
            else:
                trailer = self.read_xref_stream(pos)
                if isinstance(trailer.get("Prev"), int):
                    queue.append(trailer["Prev"])
            for key, value in trailer.items():
                self.trailer.setdefault(key, value)

    def read_table(self, pos):
        while True:
            pos = SKIP.match(self.buf, pos).end()
            if self.buf[pos:pos + 7] == b"trailer":
                return parse(self.buf, pos + 7)[0]
            m = re.compile(rb"(\d+)[ \t]+(\d+)").match(self.buf, pos)
            if not m:
                raise ValueError("bad xref table")
            first, count = int(m.group(1)), int(m.group(2))
            pos = m.end()
            entry = re.compile(rb"[\x00\t\n\x0c\r ]*(\d+)[ \t]+(\d+)[ \t]+([nf])")
            for i in range(count):
                e = entry.match(self.buf, pos)
                if not e:
                    raise ValueError("bad xref entry")
                pos = e.end()
                if e.group(3) == b"n":
                    self.entries.setdefault(first + i, (1, int(e.group(1))))
                elif first and i == 0 and int(e.group(2)) == 65535:
                    first -= 1     # a common off-by-one in the subsection header

    def read_xref_stream(self, pos):
        stream = self.object_at(pos)[1]
        if not isinstance(stream, Stream):
            raise ValueError("bad xref stream")
        d = stream.dict
        data = self.decode(stream)
        widths = d["W"]
        index = d.get("Index", [0, d["Size"]])
        p = 0
        for first, count in zip(index[::2], index[1::2]):
            for num in range(first, first + count):
                fields = []
                for w in widths:
                    fields.append(int.from_bytes(data[p:p + w], "big"))
                    p += w
                kind = fields[0] if widths[0] else 1
                if kind == 1:
                    self.entries.setdefault(num, (1, fields[1]))
                elif kind == 2:
                    self.entries.setdefault(num, (2, fields[1], fields[2]))
        return d

    def rebuild(self):
        """Damaged file: find every object by scanning; later definitions win."""
        self.cache, self.entries, self.trailer, self.streams = {}, {}, {}, {}
        for m in re.finditer(rb"(?<![0-9])(\d{1,10})[\x00\t\n\x0c\r ]+\d{1,5}[\x00\t\n\x0c\r ]+obj(?![A-Za-z])", self.buf):
            self.entries[int(m.group(1))] = (1, m.start() - self.base)
        roots = []
        for m in re.finditer(rb"trailer", self.buf):
            try:
                t = parse(self.buf, m.end())[0]
                self.trailer.update(t)
            except Exception:
                pass
        for num, entry in sorted(self.entries.items(), key=lambda kv: kv[1][1]):
            try:
                obj = self.get(num)
            except Exception:
                continue
            d = obj.dict if isinstance(obj, Stream) else obj
            if not isinstance(d, dict):
                continue
            kind = d.get("Type")
            if kind == "XRef":
                for key in ("Root", "Info", "Encrypt", "ID"):
                    if key in d:
                        self.trailer[key] = d[key]
            elif kind == "Catalog":
                roots.append(Ref(num))
            elif kind == "ObjStm":
                try:
                    for i, (inner, _) in enumerate(self.object_stream(num)[1]):
                        if self.entries.get(inner, (1, -1))[1] < entry[1]:
                            self.entries[inner] = (2, num, i)
                            self.cache.pop(inner, None)
                except Exception:
                    pass
        if "Encrypt" in self.trailer:
            raise Unsupported("encrypted")
        self.catalog = self.resolve(self.trailer.get("Root"))
        if not isinstance(self.catalog, dict) and roots:
            self.trailer["Root"] = roots[-1]
            self.catalog = self.resolve(roots[-1])
        if not isinstance(self.catalog, dict):
            raise Unsupported("no catalog")
        self.pages = self.collect_pages()

    # ---- objects

    def object_at(self, pos):
        m = re.compile(rb"[\x00\t\n\x0c\r ]*(\d+)[\x00\t\n\x0c\r ]+(\d+)[\x00\t\n\x0c\r ]+obj").match(self.buf, pos)
        if not m:
            raise ValueError("no object at offset %d" % pos)
        obj, end = parse(self.buf, m.end())
        end = SKIP.match(self.buf, end).end()
        if isinstance(obj, dict) and self.buf[end:end + 6] == b"stream":
            start = end + 6
            if self.buf[start:start + 2] == b"\r\n":
                start += 2
            elif self.buf[start:start + 1] in (b"\n", b"\r"):
                start += 1
            length = obj.get("Length")
            if isinstance(length, Ref):
                length = self.resolve(length)
            if not (isinstance(length, int) and 0 <= length and
                    re.compile(rb"[\x00\t\n\x0c\r ]*endstream").match(self.buf, start + length)):
                stop = self.buf.find(b"endstream", start)
                if stop < 0:
                    raise ValueError("unterminated stream")
                if self.buf[stop - 2:stop] == b"\r\n":
                    stop -= 2
                elif self.buf[stop - 1:stop] in (b"\n", b"\r"):
                    stop -= 1
                length = stop - start
            obj = Stream(obj, self.buf[start:start + length])
        return int(m.group(1)), obj

    def object_stream(self, num):
        if num not in self.streams:
            stream = self.get(num)
            data = self.decode(stream)
            first, n = self.resolve(stream.dict["First"]), self.resolve(stream.dict["N"])
            numbers = data[:first].split()
            self.streams[num] = (data, [(int(numbers[2 * i]), first + int(numbers[2 * i + 1])) for i in range(n)])
        return self.streams[num]

    def get(self, num):
        if num in self.cache:
            return self.cache[num]
        entry = self.entries.get(num)
        if entry is None:
            return None
        self.cache[num] = None      # guards against reference loops while loading
        try:
            if entry[0] == 1:
                found, obj = self.object_at(entry[1] + self.base)
                if found != num:
                    raise ValueError("cross-reference points at the wrong object")
            else:
                data, table = self.object_stream(entry[1])
                index = entry[2]
                if index >= len(table) or table[index][0] != num:
                    index = next(i for i, t in enumerate(table) if t[0] == num)
                obj = parse(data, table[index][1])[0]
        except Exception:
            del self.cache[num]
            raise
        self.cache[num] = obj
        return obj

    def resolve(self, obj):
        hops = 0
        while isinstance(obj, Ref) and hops < 32:
            obj = self.get(obj.num)
            hops += 1
        return obj

    def decode(self, stream):
        filters = self.resolve(stream.dict.get("Filter"))
        parms = self.resolve(stream.dict.get("DecodeParms"))
        filters = filters if isinstance(filters, list) else [filters] if filters else []
        parms = parms if isinstance(parms, list) else [parms] * len(filters)
        data = bytes(stream.data)
        for f, p in zip(filters, parms):
            if f not in ("FlateDecode", "Fl"):
                raise Unsupported("filter " + str(f))
            data = zlib.decompressobj().decompress(data)
            p = self.resolve(p)
            if isinstance(p, dict) and p.get("Predictor", 1) >= 10:
                data = png_unpredict(data, p.get("Colors", 1), p.get("BitsPerComponent", 8), p.get("Columns", 1))
        return data

    # ---- pages

    def collect_pages(self):
        """[(ref or None, page dict with inherited attributes filled in)] in order."""
        pages, seen, self.tree_nodes = [], set(), set()
        stack = [(self.catalog.get("Pages"), {})]
        while stack:
            ref, inherited = stack.pop()
            if isinstance(ref, Ref):
                if ref.num in seen:
                    continue
                seen.add(ref.num)
            node = self.resolve(ref)
            if not isinstance(node, dict):
                continue
            if node.get("Type") == "Pages" or "Kids" in node:
                if isinstance(ref, Ref):
                    self.tree_nodes.add(ref.num)
                down = dict(inherited)
                for key in ("Resources", "MediaBox", "CropBox", "Rotate"):
                    if key in node:
                        down[key] = node[key]
                for kid in reversed(self.resolve(node.get("Kids")) or []):
                    stack.append((kid, down))
            else:
                page = dict(node)
                for key, value in inherited.items():
                    page.setdefault(Name(key), value)
                page.setdefault(Name("MediaBox"), [0, 0, 612, 792])
                pages.append((ref if isinstance(ref, Ref) else None, page))
        return pages

    def number_tree(self, root, key="Nums"):
        """Flattens a number or name tree into a list of (key, value)."""
        out, seen, stack = [], set(), [root]
        while stack:
            ref = stack.pop()
            if isinstance(ref, Ref):
                if ref.num in seen:
                    continue
                seen.add(ref.num)
            node = self.resolve(ref)
            if not isinstance(node, dict):
                continue
            values = self.resolve(node.get(key)) or []
            out.extend((self.resolve(values[i]), values[i + 1]) for i in range(0, len(values) - 1, 2))
            stack.extend(reversed(self.resolve(node.get("Kids")) or []))
        return out


# ---------------------------------------------------------------- copying and writing

class Output:
    def __init__(self):
        self.objects = [None]       # index = object number

    def new(self, obj=None):
        self.objects.append(obj)
        return Ref(len(self.objects) - 1)

    def set(self, ref, obj):
        self.objects[ref.num] = obj

    def __getitem__(self, ref):
        return self.objects[ref.num]


class Importer:
    """Brings objects of one input into the output, renumbering references as it goes."""

    def __init__(self, doc, out, adjust=None):
        self.doc, self.out, self.adjust = doc, out, adjust
        self.map, self.queue = {}, []

    def ref(self, r):
        new = self.map.get(r.num)
        if new is None:
            new = self.map[r.num] = self.out.new()
            self.queue.append((r.num, new))
        return new

    def value(self, obj):
        kind = type(obj)
        if kind is Ref:
            return self.ref(obj)
        if kind is list:
            return [self.value(v) for v in obj]
        if kind is dict:
            return self.dictionary(obj)
        if kind is Stream:
            d = {k: v for k, v in obj.dict.items() if k != "Length"}
            return Stream(self.dictionary(d), obj.data)
        return obj

    def dictionary(self, d):
        if self.adjust:
            d = self.adjust(self, d)
        return {k: self.value(v) for k, v in d.items()}

    def drain(self):
        while self.queue:
            num, new = self.queue.pop()
            try:
                obj = self.doc.get(num)
            except Exception as e:
                log("skipping unreadable object %d: %s" % (num, e))
                obj = None
            self.out.set(new, self.value(obj))


NAME_UNSAFE = re.compile(r"[^!-~]|[()<>\[\]{}/%#]")


def serialize(obj, parts):
    kind = type(obj)
    if kind is Ref:
        parts.append(b"%d %d R" % (obj.num, obj.gen))
    elif kind is Name:
        parts.append(b"/" + NAME_UNSAFE.sub(lambda m: "#%02X" % (ord(m.group()) & 255), obj).encode("latin-1"))
    elif kind is bool:
        parts.append(b"true" if obj else b"false")
    elif kind is int:
        parts.append(b"%d" % obj)
    elif kind is Real:
        parts.append(obj.raw)
    elif kind is float:
        parts.append(("%.6f" % obj).rstrip("0").rstrip(".").encode())
    elif kind is Str:
        parts.append(obj.raw)
    elif kind is list:
        parts.append(b"[")
        for i, v in enumerate(obj):
            if i:
                parts.append(b" ")
            serialize(v, parts)
        parts.append(b"]")
    elif kind is dict:
        parts.append(b"<<")
        for k, v in obj.items():
            serialize(Name(k), parts)
            parts.append(b" ")
            serialize(v, parts)
        parts.append(b">>")
    elif obj is None:
        parts.append(b"null")
    else:
        raise TypeError("cannot write %r" % kind)


def body(obj):
    parts = []
    if type(obj) is Stream:
        d = dict(obj.dict)
        d[Name("Length")] = len(obj.data)
        serialize(d, parts)
        return b"".join(parts), obj.data
    serialize(obj, parts)
    return b"".join(parts), None


def write(out, path, root, info, version):
    digest = hashlib.md5()
    temp = path + ".part"
    with open(temp, "wb") as f:
        position = 0

        def emit(data):
            nonlocal position
            f.write(data)
            digest.update(data)
            position += len(data)

        emit(b"%%PDF-%s\n%%\xe2\xe3\xcf\xd3\n" % version.encode())
        offsets = [None] * len(out.objects)
        for num in range(1, len(out.objects)):
            if out.objects[num] is DROPPED:
                continue
            offsets[num] = position
            head, data = body(out.objects[num])
            emit(b"%d 0 obj\n" % num)
            emit(head)
            if data is not None:
                emit(b"\nstream\n")
                emit(data)
                emit(b"\nendstream")
            emit(b"\nendobj\n")
        start = position
        emit(b"xref\n0 %d\n0000000000 65535 f \n" % len(out.objects))
        for num in range(1, len(out.objects)):
            emit(b"0000000000 65535 f \n" if offsets[num] is None else b"%010d 00000 n \n" % offsets[num])
        ident = pstr(digest.digest())
        trailer = {Name("Size"): len(out.objects), Name("Root"): root, Name("ID"): [ident, ident]}
        if info:
            trailer[Name("Info")] = info
        parts = [b"trailer\n"]
        serialize(trailer, parts)
        parts.append(b"\nstartxref\n%d\n%%%%EOF\n" % start)
        f.write(b"".join(parts))
    os.replace(temp, path)


DROPPED = object()


def share_duplicates(out):
    """Identical fonts, images and other streams from different files are stored once."""
    for _ in range(3):      # each round also merges streams that only differed by already-merged references
        first, replaced = {}, {}
        for num in range(1, len(out.objects)):
            obj = out.objects[num]
            if type(obj) is not Stream or "StructParent" in obj.dict or "StructParents" in obj.dict:
                continue
            head, data = body(obj)
            key = hashlib.sha256(b"%d " % len(head) + head + data).digest()
            if key in first:
                replaced[num] = first[key]
                out.objects[num] = DROPPED
            else:
                first[key] = num
        if not replaced:
            return

        def fix(o):
            if type(o) is Ref:
                return Ref(replaced[o.num]) if o.num in replaced else o
            if type(o) is list:
                return [fix(v) for v in o]
            if type(o) is dict:
                return {k: fix(v) for k, v in o.items()}
            if type(o) is Stream:
                return Stream(fix(o.dict), o.data)
            return o

        for num in range(1, len(out.objects)):
            if out.objects[num] is not DROPPED:
                out.objects[num] = fix(out.objects[num])


def N(**kwargs):
    return {Name(k): v for k, v in kwargs.items()}


def tree(pairs):
    """A one-node name or number tree's flat array."""
    return [x for pair in pairs for x in pair]


# ---------------------------------------------------------------- merge

def read_tags(doc):
    """What is needed to join one file's structure tree; None if untagged; raises if damaged."""
    root = doc.resolve(doc.catalog.get("StructTreeRoot"))
    if not isinstance(root, dict):
        return None
    kids = root.get("K")
    resolved = doc.resolve(kids)
    kids = resolved if isinstance(resolved, list) else [kids] if kids is not None else []
    stack, seen = list(kids), set()
    while stack:
        item = stack.pop()
        if isinstance(item, Ref):
            if item.num in seen:
                raise ValueError("structure element used twice")
            seen.add(item.num)
        element = doc.resolve(item)
        if isinstance(element, int):
            continue
        if not isinstance(element, dict):
            raise ValueError("broken structure element")
        if element.get("Type") in ("MCR", "OBJR"):
            continue
        k = element.get("K")
        if k is not None:
            r = doc.resolve(k)
            stack.extend(r if isinstance(r, list) else [k])
    parents = doc.number_tree(root.get("ParentTree"))
    if not parents or not all(isinstance(k, int) for k, _ in parents):
        raise ValueError("no parent tree")
    return root, kids, parents


def destinations(doc):
    """Every named destination of a file as {name bytes: destination value}."""
    found = {}
    old = doc.resolve(doc.catalog.get("Dests"))
    if isinstance(old, dict):
        for k, v in old.items():
            found[k.encode("latin-1")] = v
    names = doc.resolve(doc.catalog.get("Names"))
    if isinstance(names, dict):
        for k, v in doc.number_tree(names.get("Dests"), "Names"):
            if isinstance(k, Str):
                found[bytes(k)] = v
    return found


def is_script(doc, action):
    action = doc.resolve(action)
    return isinstance(action, dict) and action.get("S") == "JavaScript"


class Merger:
    def __init__(self):
        self.out = Output()
        self.root = self.out.new()
        self.pages_ref = self.out.new()
        self.page_refs = []
        self.used_dests = set()
        self.dest_pairs = []            # (name, value)
        self.outline_items = []         # (title, first page ref, [child dicts], importer)
        self.labels, self.has_labels = [], False
        self.fields, self.field_names, self.form = [], set(), {}
        self.struct_root = self.out.new()
        self.struct_kids, self.parent_tree, self.next_key = [], [], 0
        self.role_map, self.class_map, self.ids, self.namespaces = {}, {}, {}, []
        self.ocgs, self.oc = [], {"ON": [], "OFF": [], "Order": [], "Locked": [], "RBGroups": [], "AS": []}
        self.files, self.file_names = [], set()
        self.tagged_pages = 0
        self.lang, self.intents, self.version = None, None, "1.7"

    def add(self, doc, title):
        try:
            tags = read_tags(doc)
        except Exception as e:
            log("dropping the tags of %s: %s" % (title, e))
            tags = None
        offset = self.next_key

        dests = destinations(doc)
        renamed = {}
        for name in dests:
            new, n = name, 1
            while new in self.used_dests:
                n += 1
                new = name + b"_%d" % n
            self.used_dests.add(new)
            renamed[name] = new

        def new_dest(value):
            if isinstance(value, Name):
                value = value.encode("latin-1")
            if isinstance(value, (Str, bytes)) and bytes(value) in renamed:
                return pstr(renamed[bytes(value)])
            return None

        def adjust(importer, d):
            changed = None

            def edit():
                nonlocal changed
                if changed is None:
                    changed = dict(d)
                return changed

            if "Dest" in d:
                v = new_dest(doc.resolve(d["Dest"]))
                if v is not None:
                    edit()[Name("Dest")] = v
            if d.get("S") == "GoTo" and "D" in d:
                v = new_dest(doc.resolve(d["D"]))
                if v is not None:
                    edit()[Name("D")] = v
            for key in ("StructParent", "StructParents"):
                if key in d and isinstance(doc.resolve(d[key]), int):
                    if tags:
                        edit()[Name(key)] = doc.resolve(d[key]) + offset
                    else:
                        del edit()[key]
            if "AA" in d:
                del edit()["AA"]
            if "A" in d and is_script(doc, d["A"]):
                del edit()["A"]
            if not tags and "SE" in d:
                del edit()["SE"]
            return d if changed is None else changed

        imp = Importer(doc, self.out, adjust)

        # Old page tree nodes and the old catalog must not drag the input's skeleton along.
        for num in doc.tree_nodes:
            imp.map[num] = self.pages_ref
        root_ref = doc.trailer.get("Root")
        if isinstance(root_ref, Ref):
            imp.map[root_ref.num] = self.root
        if tags:
            old_root = doc.catalog.get("StructTreeRoot")
            if isinstance(old_root, Ref):
                imp.map[old_root.num] = self.struct_root
        elif isinstance(doc.catalog.get("StructTreeRoot"), Ref):
            imp.map[doc.catalog["StructTreeRoot"].num] = self.out.new()

        refs = []
        for ref, page in doc.pages:
            new = self.out.new()
            if ref is not None:
                imp.map[ref.num] = new
            refs.append(new)
        start = len(self.page_refs)
        for new, (ref, page) in zip(refs, doc.pages):
            d = imp.dictionary({k: v for k, v in page.items() if k not in ("Parent", "B")})
            d[Name("Type")] = Name("Page")
            d[Name("Parent")] = self.pages_ref
            self.out.set(new, d)
        self.page_refs.extend(refs)

        for name, value in dests.items():
            self.dest_pairs.append((renamed[name], imp.value(value)))

        self.add_outline(doc, imp, title, refs[0])
        self.add_labels(doc, start)
        self.add_form(doc, imp)
        if tags:
            self.add_tags(doc, imp, tags, offset)
            self.tagged_pages += len(refs)
        self.add_layers(doc, imp)
        self.add_attachments(doc, imp)

        if self.lang is None and isinstance(doc.resolve(doc.catalog.get("Lang")), Str):
            self.lang = doc.resolve(doc.catalog["Lang"])
        if self.intents is None and "OutputIntents" in doc.catalog:
            self.intents = imp.value(doc.catalog["OutputIntents"])
        if re.fullmatch(r"\d\.\d", doc.version):
            self.version = max(self.version, doc.version)
        imp.drain()

    def add_outline(self, doc, imp, title, first_page):
        seen = set()

        def walk(ref, depth):
            items = []
            while ref is not None and depth < 60:
                if isinstance(ref, Ref):
                    if ref.num in seen:
                        break
                    seen.add(ref.num)
                node = doc.resolve(ref)
                if not isinstance(node, dict):
                    break
                keep = {k: node[k] for k in ("Dest", "A", "SE", "C", "F") if k in node}
                d = imp.dictionary(keep)
                d[Name("Title")] = doc.resolve(node.get("Title")) or pstr(b"")
                count = doc.resolve(node.get("Count"))
                items.append((d, walk(node.get("First"), depth + 1), isinstance(count, int) and count > 0))
                ref = node.get("Next")
            return items

        outlines = doc.resolve(doc.catalog.get("Outlines"))
        children = walk(outlines.get("First"), 0) if isinstance(outlines, dict) else []
        top = N(Title=text_string(title), Dest=[first_page, Name("XYZ"), None, None, None])
        self.outline_items.append((top, children, False))

    def add_labels(self, doc, start):
        labels = doc.number_tree(doc.catalog.get("PageLabels")) if "PageLabels" in doc.catalog else []
        if labels:
            self.has_labels = True
            if not any(k == 0 for k, _ in labels):
                self.labels.append((start, N(S=Name("D"))))
            for key, value in sorted(labels, key=lambda kv: kv[0]):
                if key < len(doc.pages):
                    d = doc.resolve(value)
                    self.labels.append((start + key, {k: doc.resolve(v) for k, v in d.items()}))
        else:
            self.labels.append((start, N(S=Name("D"), St=1)))

    def add_form(self, doc, imp):
        form = doc.resolve(doc.catalog.get("AcroForm"))
        if not isinstance(form, dict):
            return
        taken = set()
        for field in doc.resolve(form.get("Fields")) or []:
            node = doc.resolve(field)
            if not isinstance(node, dict):
                continue
            new = imp.value(field)
            imp.drain()
            d = self.out[new] if isinstance(new, Ref) else new
            title = doc.resolve(node.get("T"))
            if isinstance(title, Str) and isinstance(d, dict):
                utf16 = title.startswith(b"\xfe\xff")
                name = title.decode("utf-16") if utf16 else title.decode("latin-1")
                candidate, n = name, 1
                while candidate in self.field_names:
                    n += 1
                    candidate = "%s_%d" % (name, n)
                if candidate != name:
                    d[Name("T")] = text_string(candidate)
                taken.add(candidate)
            self.fields.append(new)
        self.field_names |= taken
        resources = doc.resolve(form.get("DR"))
        if isinstance(resources, dict):
            merged = self.form.setdefault(Name("DR"), {})
            for category, value in resources.items():
                value = doc.resolve(value)
                if isinstance(value, dict):
                    target = merged.setdefault(category, {})
                    for k, v in value.items():
                        if k not in target:
                            target[k] = imp.value(v)
                else:
                    merged.setdefault(category, imp.value(value))
        if doc.resolve(form.get("NeedAppearances")):
            self.form[Name("NeedAppearances")] = True
        if isinstance(doc.resolve(form.get("SigFlags")), int):
            self.form[Name("SigFlags")] = self.form.get("SigFlags", 0) | doc.resolve(form["SigFlags"])
        for key in ("DA", "Q"):
            if key in form:
                self.form.setdefault(Name(key), imp.value(form[key]))

    def add_tags(self, doc, imp, tags, offset):
        root, kids, parents = tags
        for kid in kids:
            new = imp.value(kid)
            imp.drain()
            element = self.out[new] if isinstance(new, Ref) else new
            if isinstance(element, dict):
                element[Name("P")] = self.struct_root
            self.struct_kids.append(new)
        for key, value in parents:
            self.parent_tree.append((key + offset, imp.value(value)))
        highest = max(k for k, _ in parents)
        declared = doc.resolve(root.get("ParentTreeNextKey"))
        self.next_key = offset + max(highest + 1, declared if isinstance(declared, int) else 0)
        for target, key in ((self.role_map, "RoleMap"), (self.class_map, "ClassMap")):
            values = doc.resolve(root.get(key))
            if isinstance(values, dict):
                for k, v in values.items():
                    if k not in target:
                        target[k] = imp.value(v)
        if "IDTree" in root:
            for k, v in doc.number_tree(root["IDTree"], "Names"):
                if isinstance(k, Str):
                    self.ids.setdefault(bytes(k), imp.value(v))
        for space in doc.resolve(root.get("Namespaces")) or []:
            self.namespaces.append(imp.value(space))

    def add_layers(self, doc, imp):
        props = doc.resolve(doc.catalog.get("OCProperties"))
        if not isinstance(props, dict):
            return
        groups = [imp.value(g) for g in doc.resolve(props.get("OCGs")) or []]
        self.ocgs.extend(groups)
        config = doc.resolve(props.get("D")) or {}
        values = {k: imp.value(doc.resolve(config.get(k)) or []) for k in self.oc}
        if config.get("BaseState") == "OFF":
            on = {r.num for r in values["ON"] if isinstance(r, Ref)}
            values["OFF"] = [g for g in groups if g.num not in on]
        for key, value in values.items():
            self.oc[key].extend(value)
        if "Order" not in config:
            self.oc["Order"].extend(groups)

    def add_attachments(self, doc, imp):
        names = doc.resolve(doc.catalog.get("Names"))
        if not isinstance(names, dict) or "EmbeddedFiles" not in names:
            return
        for k, v in doc.number_tree(names["EmbeddedFiles"], "Names"):
            name, n = bytes(k), 1
            while name in self.file_names:
                n += 1
                name = bytes(k) + b"_%d" % n
            self.file_names.add(name)
            self.files.append((name, imp.value(v)))

    def build_outline(self, outline_root, items):
        """Writes `items` as the children of `outline_root`; returns (first, last, visible count)."""
        refs = [self.out.new() for _ in items]
        visible = 0
        for i, (d, children, opened) in enumerate(items):
            d = dict(d)
            d[Name("Parent")] = outline_root
            if i:
                d[Name("Prev")] = refs[i - 1]
            if i + 1 < len(refs):
                d[Name("Next")] = refs[i + 1]
            visible += 1
            if children:
                first, last, count = self.build_outline(refs[i], children)
                d[Name("First")], d[Name("Last")] = first, last
                d[Name("Count")] = count if opened else -count
                if opened:
                    visible += count
            self.out.set(refs[i], d)
        return refs[0], refs[-1], visible

    def finish(self, path, title):
        out = self.out
        catalog = N(Type=Name("Catalog"), Pages=self.pages_ref, PageMode=Name("UseOutlines"))
        out.set(self.pages_ref, N(Type=Name("Pages"), Kids=self.page_refs, Count=len(self.page_refs)))

        outlines = out.new()
        first, last, count = self.build_outline(outlines, self.outline_items)
        out.set(outlines, N(Type=Name("Outlines"), First=first, Last=last, Count=count))
        catalog[Name("Outlines")] = outlines

        names = {}
        if self.dest_pairs:
            pairs = [(pstr(k), v) for k, v in sorted(self.dest_pairs, key=lambda kv: kv[0])]
            names[Name("Dests")] = out.new(N(Names=tree(pairs)))
        if self.files:
            pairs = [(pstr(k), v) for k, v in sorted(self.files, key=lambda kv: kv[0])]
            names[Name("EmbeddedFiles")] = out.new(N(Names=tree(pairs)))
        if names:
            catalog[Name("Names")] = names
        if self.has_labels:
            catalog[Name("PageLabels")] = N(Nums=tree(self.labels))
        if self.fields:
            form = dict(self.form)
            form[Name("Fields")] = self.fields
            catalog[Name("AcroForm")] = out.new(form)
        if self.struct_kids:
            root = N(Type=Name("StructTreeRoot"), K=self.struct_kids, ParentTreeNextKey=self.next_key,
                     ParentTree=out.new(N(Nums=tree(sorted(self.parent_tree, key=lambda kv: kv[0])))))
            if self.role_map:
                root[Name("RoleMap")] = self.role_map
            if self.class_map:
                root[Name("ClassMap")] = self.class_map
            if self.ids:
                root[Name("IDTree")] = out.new(N(Names=tree((pstr(k), v) for k, v in sorted(self.ids.items()))))
            if self.namespaces:
                root[Name("Namespaces")] = self.namespaces
            out.set(self.struct_root, root)
            catalog[Name("StructTreeRoot")] = self.struct_root
            # Preview and PDFKit take text in drawing order from a "Marked" document and by layout
            # otherwise, for every page alike; follow whichever most pages were made for.
            if 2 * self.tagged_pages >= len(self.page_refs):
                catalog[Name("MarkInfo")] = N(Marked=True)
        if self.ocgs:
            config = {Name(k): v for k, v in self.oc.items() if v}
            catalog[Name("OCProperties")] = N(OCGs=self.ocgs, D=config)
        if self.lang is not None:
            catalog[Name("Lang")] = self.lang
        if self.intents is not None:
            catalog[Name("OutputIntents")] = self.intents
        if title:
            catalog[Name("ViewerPreferences")] = N(DisplayDocTitle=True)
        out.set(self.root, catalog)
        info = out.new(N(Title=text_string(title or ""), Producer=text_string("Word to PDF")))
        share_duplicates(out)
        write(out, path, self.root, info, self.version)


def open_document(path, title):
    try:
        return Document(path)
    except Unsupported as e:
        log("%s: %s" % (title, e))
        raise Unsupported("“%s” is password-protected or damaged." % title)
    except Exception as e:
        log("%s: %r" % (title, e))
        raise Unsupported("“%s” couldn’t be read." % title)


def merge(spec, output):
    merger = Merger()
    for item in spec["files"]:
        title = item.get("title") or os.path.splitext(os.path.basename(item["path"]))[0]
        doc = open_document(item["path"], title)
        try:
            merger.add(doc, title)
        except Exception as e:
            log("%s: %r" % (title, e))
            raise Unsupported("“%s” couldn’t be combined." % title)
    merger.finish(output, spec.get("title"))


# ---------------------------------------------------------------- overlay

def box(doc, page, key):
    value = doc.resolve(page.get(key))
    if not isinstance(value, list) or len(value) != 4:
        return None
    a, b, c, d = (float(doc.resolve(v)) for v in value)
    return min(a, c), min(b, d), max(a, c), max(b, d)


def placement(doc, page):
    """The matrix from the page's displayed space to its own coordinates."""
    media = box(doc, page, "MediaBox") or (0, 0, 612, 792)
    crop = box(doc, page, "CropBox") or media
    x0, y0 = max(media[0], crop[0]), max(media[1], crop[1])
    x1, y1 = min(media[2], crop[2]), min(media[3], crop[3])
    if x1 <= x0 or y1 <= y0:
        x0, y0, x1, y1 = media
    rotate = doc.resolve(page.get("Rotate")) or 0
    return {0: (1, 0, 0, 1, x0, y0), 90: (0, 1, -1, 0, x1, y0),
            180: (-1, 0, 0, -1, x1, y1), 270: (0, -1, 1, 0, x0, y1)}[int(rotate) % 360 // 90 * 90]


def overlay(spec, output):
    doc = open_document(spec["pdf"], "This PDF")
    top = open_document(spec["overlay"], "The text layer")
    out = Output()
    root = out.new()
    imp = Importer(doc, out)
    root_ref = doc.trailer["Root"]
    if isinstance(root_ref, Ref):
        imp.map[root_ref.num] = root
    out.set(root, imp.value(doc.catalog))
    info = imp.value(doc.trailer.get("Info"))
    imp.drain()

    over = Importer(top, out)
    prolog = out.new(Stream({}, b"q\n"))
    for index, number in enumerate(spec["pages"]):
        if not (0 < number <= len(doc.pages)) or index >= len(top.pages):
            continue
        ref, page = doc.pages[number - 1]
        if ref is None:
            raise Unsupported("This PDF couldn’t be changed.")
        target = out[imp.map[ref.num]]
        source = top.pages[index][1]

        contents = top.resolve(source.get("Contents"))
        parts = contents if isinstance(contents, list) else [source.get("Contents")]
        streams = [s for s in (top.resolve(p) for p in parts) if isinstance(s, Stream)]
        if not streams:
            continue
        form = N(Type=Name("XObject"), Subtype=Name("Form"),
                 BBox=over.value(top.resolve(source["MediaBox"])),
                 Resources=over.value(top.resolve(source.get("Resources")) or {}))
        if len(streams) == 1:
            for key in ("Filter", "DecodeParms"):
                if key in streams[0].dict:
                    form[Name(key)] = over.value(streams[0].dict[key])
            data = streams[0].data
        else:
            form[Name("Filter")] = Name("FlateDecode")
            data = zlib.compress(b"\n".join(top.decode(s) for s in streams))
        form_ref = out.new(Stream(form, data))

        # Resource dictionaries are often shared between pages, so this page gets its own copy.
        resources = dict(doc.resolve(page.get("Resources")) or {})
        xobjects = dict(doc.resolve(resources.get("XObject")) or {})
        name, n = "WtpText", 0
        while name in xobjects:
            n += 1
            name = "WtpText%d" % n
        resources = imp.value({k: v for k, v in resources.items() if k != "XObject"})
        resources[Name("XObject")] = imp.value(xobjects)
        resources[Name("XObject")][Name(name)] = form_ref
        target[Name("Resources")] = resources

        old = doc.resolve(page.get("Contents"))
        old = old if isinstance(old, list) else [page["Contents"]] if "Contents" in page else []
        matrix = " ".join("%.4f" % v for v in placement(doc, page))
        epilog = out.new(Stream({}, ("\nQ\nq %s cm /%s Do Q\n" % (matrix, name)).encode()))
        target[Name("Contents")] = [prolog] + [imp.value(c) for c in old] + [epilog]
    over.drain()
    imp.drain()
    version = max(doc.version, "1.5") if re.fullmatch(r"\d\.\d", doc.version) else "1.7"
    write(out, output, root, info if isinstance(info, Ref) else None, version)


# ---------------------------------------------------------------- command line

def log(message):
    print(message, file=sys.stderr)


def main():
    try:
        command, spec_path, output = sys.argv[1:4]
        with open(spec_path, encoding="utf-8") as f:
            spec = json.load(f)
        {"merge": merge, "overlay": overlay}[command](spec, output)
        reply = {"ok": True}
    except Unsupported as e:
        reply = {"ok": False, "error": str(e), "code": "unsupported"}
    except Exception as e:
        import traceback
        traceback.print_exc()
        reply = {"ok": False, "error": "The PDFs couldn’t be combined.", "code": "unsupported"}
    print(json.dumps(reply))


if __name__ == "__main__":
    main()
