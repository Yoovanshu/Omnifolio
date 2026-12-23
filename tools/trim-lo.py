#!/usr/bin/env python3
"""Trims a LibreOffice.app down to what "Word to PDF" needs, headless: Word-family documents (docx, doc,
rtf, odt, docm, dotx) -> Writer, PowerPoint-family decks -> Impress, both -> PDF / OOXML export, and
PDF -> Impress (PDF import) for PDF -> PowerPoint.

usage: trim-lo.py <LibreOffice.app> [--dry-run] [--aggressive] [--only group,group] [--skip group,group] [--list]

* Works in place and is idempotent: a second run finds nothing left to remove.
* Deletes only whole, named groups of files (see GROUPS). Everything not listed is kept. In particular it
  keeps every bundled font, Python + UNO, the PDF export filters, the Writer / Word / RTF / ODF filters,
  Impress with its layout definitions and the PowerPoint filters, the PDF import library and its
  xpdfimport helper, Math, charts, the locale data, LICENSE and NOTICE, and English (and es/fr) hyphenation patterns.
* A native library is only deleted if no remaining Mach-O file links to it (checked with otool -L).
* It needs no network and calls only otool.
* The signature is invalid afterwards: re-sign with tools/sign-bundle.py.
"""
import os
import re
import shutil
import subprocess
import sys

MAGIC = {b"\xcf\xfa\xed\xfe", b"\xce\xfa\xed\xfe", b"\xca\xfe\xba\xbe", b"\xbe\xba\xfe\xca"}

# ---------------------------------------------------------------------------------------------------
# Group definitions. Paths are relative to <app>/Contents and may use glob-ish * in the last component.
# ---------------------------------------------------------------------------------------------------
R = "Resources/"
F = "Frameworks/"
PY = F + "LibreOfficePython.framework/Versions/3.12/"
PYLIB = PY + "lib/python3.12/"

GROUPS = {}


def group(name, desc):
    def deco(fn):
        GROUPS[name] = (desc, fn)
        return fn
    return deco


@group("docs", "help, gallery, templates, wizards, tip-of-the-day, sample macros, toolbar previews, readmes, credits, logos, GL shaders")
def g_docs(app):
    paths = [R + p for p in ("help", "gallery", "template", "wizards", "tipoftheday", "toolbarmode", "readmes",
                            "CREDITS.fodt", "glade", "shell", "opengl", "opencl", "Scripts")]
    return paths


@group("icons-misc", "document-type Finder icons (main.icns stays)")
def g_icons(app):
    return [R + n for n in os.listdir(os.path.join(app, "Contents", "Resources"))
            if n.endswith(".icns") and n != "main.icns"]


@group("locales", "all *.lproj localisations except en and Base")
def g_locales(app):
    base = os.path.join(app, "Contents", "Resources")
    return [R + n for n in os.listdir(base) if n.endswith(".lproj") and n not in ("en.lproj", "Base.lproj")]


@group("ui-config", "icon themes other than colibre, and the dialog definitions of Calc/Draw/Base (Impress's stay: soffice crashes without them)")
def g_ui(app):
    cfg = os.path.join(app, "Contents", "Resources", "config")
    out = [R + "config/" + n for n in os.listdir(cfg) if n.startswith("images_") and n != "images_colibre.zip"]
    for n in ("scalc", "sdraw", "dbapp", "dbquery", "dbtdata", "dbbrowser", "dbtable", "dbrelation",
              "dbreport", "sabpilot", "sbibliography", "spropctrlr", "scanner", "BasicIDE"):
        out.append(R + "config/soffice.cfg/modules/" + n)
    # Both of Impress's directories stay: soffice.cfg/simpress holds the slide layout lists it reads while
    # importing, and without modules/simpress soffice dies while opening a .pptx, even headless (tested).
    out.append(R + "config/soffice.cfg/dbaccess")
    return out


@group("java-firebird", "Java jars, bundled Firebird database, Java glue libraries")
def g_java(app):
    out = [R + "java", R + "firebird"]
    out += [F + n for n in ("libjavavmlo.dylib", "libjava_uno.dylib", "libjava_uno.jnilib", "libjavaloaderlo.dylib",
                            "libjuh.jnilib", "libjuhx.dylib", "libjpipe.jnilib", "libhsqldb.jnilib")]
    return out


@group("bundle-extras", "QuickLook/Spotlight plug-ins, unused command-line helpers")
def g_extras(app):
    return ["PlugIns", "Library", "MacOS/opencltest"]


@group("xslt-extras", "XSLT filters for formats other than Word 2003 XML (docbook, xhtml, UOF, spreadsheetml)")
def g_xslt(app):
    return [R + "xslt/docbook", R + "xslt/export/xhtml", R + "xslt/export/uof", R + "xslt/export/spreadsheetml",
            R + "xslt/import/uof", R + "xslt/import/spreadsheetml"]


@group("dictionaries", "spelling dictionaries, thesauri, grammar checker, solver extension (hyphenation patterns stay)")
def g_dict(app):
    return []   # handled by a dedicated function (it rewrites the extension manifests), see trim_dictionaries()


@group("python-dev", "pip, setuptools, ensurepip, lib2to3, pydoc data, C headers/config, test-only extension modules")
def g_python(app):
    out = [PYLIB + "site-packages/pip", PYLIB + "site-packages/setuptools", PYLIB + "site-packages/_distutils_hack",
           PYLIB + "ensurepip", PYLIB + "lib2to3", PYLIB + "pydoc_data", PYLIB + "config-3.12-darwin",
           PY + "include", PY + "Headers", PY + "share"]
    dyn = os.path.join(app, "Contents", PYLIB, "lib-dynload")
    if os.path.isdir(dyn):
        out += [PYLIB + "lib-dynload/" + n for n in os.listdir(dyn)
                if re.match(r"(_test|_xxtestfuzz|_ctypes_test|xxlimited)", n)]
    return out


NATIVE_UNUSED = ["libsduilo.dylib", "libPresentationMinimizerlo.dylib", "libEngine12.dylib",
                       "libpostgresql-sdbc-impllo.dylib", "libjdbclo.dylib", "libmacabdrv1.dylib", "libldapbe2lo.dylib",
                       "libabplo.dylib", "libdbplo.dylib", "libupdchklo.dylib",
                       "libupdatecheckuilo.dylib", "libdeploymentgui.dylib",
                       "libscuilo.dylib", "libvbaobjlo.dylib", "libpcrlo.dylib"]


@group("native-libs", "Impress/Draw dialogs, Base (Firebird, PostgreSQL, JDBC, address book, form property browser), Calc dialogs and Excel VBA, update check, extension GUI")
def g_native(app):
    return [F + n for n in NATIVE_UNUSED]


# NOT removed on purpose: the Calc engine (libsclo, libscfiltlo, Resources/calc). A docx with an embedded Excel
# worksheet is rendered by loading the worksheet in Calc; without it the table silently vanishes from the PDF
# (tested: 28.8 MB saved, ole-calc.docx loses its table). Math, charts and the Writer/Word filters are kept too.


@group("ui-dialogs", "OPT-IN: dialog (.ui) definitions of Writer, cui, chart, Math, and unused svx dialogs")
def g_ui_dialogs(app):
    base = os.path.join(app, "Contents", "Resources", "config", "soffice.cfg")
    out = [R + "config/soffice.cfg/modules/" + m + "/ui" for m in ("swriter", "schart", "smath")]
    out.append(R + "config/soffice.cfg/cui/ui")
    svx_keep = {"applystylebox.ui", "fontnamebox.ui", "fontsizebox.ui", "selectionmenu.ui", "stylemenu.ui"}
    d = os.path.join(base, "svx", "ui")
    if os.path.isdir(d):
        out += [R + "config/soffice.cfg/svx/ui/" + n for n in os.listdir(d) if n not in svx_keep]
    return out


@group("python-extras", "OPT-IN: unittest, xmlrpc, wsgiref, turtle, pydoc, doctest, profilers, mail/ftp clients, sqlite3, dbm, _ssl/_hashlib")
def g_python_extras(app):
    names = ["unittest", "xmlrpc", "wsgiref", "turtle.py", "pydoc.py", "doctest.py", "pdb.py", "profile.py", "cProfile.py",
             "pstats.py", "ftplib.py", "imaplib.py", "poplib.py", "nntplib.py", "smtplib.py", "telnetlib.py", "sqlite3", "dbm",
             "venv", "idlelib", "tkinter", "turtledemo", "cgi.py", "cgitb.py"]
    out = [PYLIB + n for n in names]
    out += [PYLIB + "lib-dynload/" + n for n in ("_sqlite3.cpython-312-darwin.so", "_dbm.cpython-312-darwin.so",
                                                 "_ssl.cpython-312-darwin.so", "_hashlib.cpython-312-darwin.so")]
    pyc = os.path.join(app, "Contents", PYLIB, "__pycache__")
    if os.path.isdir(pyc):
        out += [PYLIB + "__pycache__/" + n for n in os.listdir(pyc)
                if re.match(r"(turtle|pydoc|doctest|pdb|profile|cProfile|pstats|ftplib|imaplib|poplib|nntplib|smtplib|telnetlib|cgi|cgitb)\.", n)]
    return out


DEFAULT_GROUPS = ["docs", "icons-misc", "locales", "ui-config", "java-firebird", "bundle-extras", "xslt-extras",
                  "dictionaries", "python-dev", "native-libs"]     # ui-dialogs / python-extras only with --aggressive or --only


# ---------------------------------------------------------------------------------------------------

def disk_size(path):
    """Disk usage in bytes (allocated blocks), counting each inode once, not following symlinks."""
    total, seen = 0, set()

    def one(p):
        nonlocal total
        st = os.lstat(p)
        if (st.st_dev, st.st_ino) in seen:
            return
        seen.add((st.st_dev, st.st_ino))
        total += st.st_blocks * 512

    if os.path.islink(path) or os.path.isfile(path):
        one(path)
        return total
    for d, dirs, files in os.walk(path):
        one(d)
        for f in files:
            one(os.path.join(d, f))
    return total


def is_macho(p):
    try:
        if os.path.islink(p) or not os.path.isfile(p):
            return False
        with open(p, "rb") as f:
            return f.read(4) in MAGIC
    except OSError:
        return False


def link_deps(path):
    """basenames of the @rpath/@loader_path/@executable_path libraries a Mach-O file links to."""
    r = subprocess.run(["otool", "-L", path], capture_output=True, text=True)
    out = set()
    for line in r.stdout.splitlines()[1:]:
        name = line.strip().split(" (")[0]
        if name.startswith("@"):
            out.add(os.path.basename(name))
    return out


def fmt(n):
    return "%7.1f MB" % (n / 1048576.0)


def trim_dictionaries(contents, dry):
    """Keeps only the hyphenation patterns of the bundled dictionary extensions; removes spelling dictionaries,
    thesauri, the Lightproof grammar checker and the Calc solver. Rewrites each extension's dictionaries.xcu
    and manifest so they don't point at deleted files. Returns (list of removed paths, list of rewritten files)."""
    ext = os.path.join(contents, "Resources", "extensions")
    removed, rewritten = [], []
    if not os.path.isdir(ext):
        return removed, rewritten
    if os.path.isdir(os.path.join(ext, "nlpsolver")):
        removed.append(os.path.join(ext, "nlpsolver"))
    for name in sorted(os.listdir(ext)):
        d = os.path.join(ext, name)
        if not (name.startswith("dict-") and os.path.isdir(d)):
            continue
        keep_exact = {"META-INF", "description.xml", "package-description.txt", "dictionaries.xcu", "README.txt"}
        for f in sorted(os.listdir(d)):
            low = f.lower()
            keep = (f in keep_exact or "hyph" in low or "licen" in low or "copying" in low)
            if not keep:
                removed.append(os.path.join(d, f))
        # dictionaries.xcu: keep only DICT_HYPH nodes
        xcu = os.path.join(d, "dictionaries.xcu")
        if os.path.exists(xcu):
            text = open(xcu, encoding="utf-8").read()
            # text-level edit (keeps the xmlns:xs declaration the oor:type="xs:string" values rely on)
            def drop(m):
                return m.group(0) if "DICT_HYPH" in m.group(0) else ""
            new = re.sub(r'[ \t]*<node oor:name="[^"]+" oor:op="fuse">.*?</node>[ \t]*\n?', drop, text, flags=re.S)
            if new != text:
                rewritten.append(xcu)
                if not dry:
                    open(xcu, "w", encoding="utf-8").write(new)
        # manifest: only dictionaries.xcu and package-description.txt remain
        man = os.path.join(d, "META-INF", "manifest.xml")
        if os.path.exists(man):
            text = open(man, encoding="utf-8").read()
            if re.search(r"Lightproof|OptionsDialog|Linguistic\.xcu", text):
                new = re.sub(r'\s*<manifest:file-entry[^>]*?(Lightproof|OptionsDialog|Linguistic\.xcu)[^>]*?/>', "", text, flags=re.S)
                rewritten.append(man)
                if not dry:
                    open(man, "w", encoding="utf-8").write(new)
    return removed, rewritten


def main():
    args = sys.argv[1:]
    if "--list" not in args and (not args or args[0].startswith("-")):
        print(__doc__)
        sys.exit(2)
    dry = "--dry-run" in args
    if "--list" in args:
        for n, (d, _) in GROUPS.items():
            print("%-14s %s%s" % (n, d, "" if n in DEFAULT_GROUPS else "  [not default]"))
        return
    app = os.path.abspath(args[0])
    only = args[args.index("--only") + 1].split(",") if "--only" in args else None
    skip = args[args.index("--skip") + 1].split(",") if "--skip" in args else []
    names = only if only else list(DEFAULT_GROUPS) + (["ui-dialogs", "python-extras"] if "--aggressive" in args else [])
    names = [n for n in names if n not in skip]
    for n in names:
        if n not in GROUPS:
            sys.exit("unknown group: " + n)
    contents = os.path.join(app, "Contents")
    if not os.path.isfile(os.path.join(contents, "MacOS", "soffice")) or not os.path.isdir(os.path.join(contents, "Resources")):
        sys.exit("not a LibreOffice.app: " + app)
    before = disk_size(app)

    # ---- plan -------------------------------------------------------------------------------------
    plan = {}     # group -> [absolute paths]
    notes = []
    for n in names:
        paths = [os.path.join(contents, p) for p in GROUPS[n][1](app)]
        if n == "dictionaries":
            rem, _ = trim_dictionaries(contents, True)
            paths += rem
        plan[n] = [p for p in paths if os.path.lexists(p)]

    # ---- native libraries: never delete one that a remaining Mach-O still links to ----------------
    fw = os.path.join(contents, "Frameworks")
    cand = {p for n in names for p in plan[n] if os.path.dirname(p) == fw and is_macho(p)}
    if cand:
        every = []
        for d, dirs, files in os.walk(contents):
            for f in files:
                p = os.path.join(d, f)
                if is_macho(p):
                    every.append(p)
        deps = {p: link_deps(p) for p in every}
        changed = True
        while changed:
            changed = False
            gone = {os.path.basename(p) for p in cand}
            for p in every:
                if p in cand or any(p.startswith(x + os.sep) for x in cand):
                    continue
                needed = deps[p] & gone
                for libname in needed:
                    victim = os.path.join(fw, libname)
                    if victim in cand:
                        cand.discard(victim)
                        notes.append("kept %s (still linked by %s)" % (libname, os.path.relpath(p, contents)))
                        changed = True
        for n in names:
            plan[n] = [p for p in plan[n] if not (os.path.dirname(p) == fw and is_macho(p) and p not in cand)]

    # ---- execute ----------------------------------------------------------------------------------
    total = 0
    print("%s%s" % ("[dry run] " if dry else "", app))
    for n in names:
        gsize = sum(disk_size(p) for p in plan[n])
        total += gsize
        print("\n== %s: %s  (%s)" % (n, fmt(gsize), GROUPS[n][0]))
        if n == "dictionaries":
            _, rew = trim_dictionaries(contents, dry)
            for r_ in rew:
                print("   rewrote", os.path.relpath(r_, contents))
        for p in plan[n]:
            print("   %s  %s" % (fmt(disk_size(p)), os.path.relpath(p, contents)))
            if not dry:
                if os.path.islink(p) or os.path.isfile(p):
                    os.remove(p)
                else:
                    shutil.rmtree(p)
        if not plan[n]:
            print("   (nothing to remove)")
    # symlinks left dangling inside the bundle
    if not dry:
        for d, dirs, files in os.walk(contents):
            for f in files + dirs:
                p = os.path.join(d, f)
                if os.path.islink(p) and not os.path.exists(p):
                    target = os.path.normpath(os.path.join(d, os.readlink(p)))
                    if target.startswith(contents):
                        print("   removed dangling link", os.path.relpath(p, contents))
                        os.remove(p)
    for n_ in notes:
        print("note:", n_)
    after = disk_size(app) if not dry else before - total
    print("\nremoved %s of %s -> %s%s" % (fmt(total), fmt(before), fmt(after), "" if dry else "  (re-sign with sign-bundle.py)"))


main()
