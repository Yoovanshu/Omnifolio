#!/usr/bin/env python3
"""Ad-hoc re-signs a bundle, inside out: every Mach-O file, then each nested bundle (deepest first),
then the bundle itself. Re-signing also drops the launch constraints TDF embeds in LibreOffice's
Python helper, which would otherwise stop it from starting under our app.

usage: sign-bundle.py <bundle> [--jobs N]
No hardened runtime is requested: ad-hoc builds aren't notarized, and with it the bundled
libraries would have to share a Team ID with the executables that load them.
"""
import os, subprocess, sys
from concurrent.futures import ThreadPoolExecutor

MAGIC = {b"\xcf\xfa\xed\xfe", b"\xce\xfa\xed\xfe", b"\xca\xfe\xba\xbe", b"\xbe\xba\xfe\xca"}
BUNDLE_EXT = (".framework", ".app", ".bundle", ".xpc", ".appex", ".plugin")


def is_macho(path):
    try:
        if os.path.islink(path) or not os.path.isfile(path):
            return False
        with open(path, "rb") as f:
            return f.read(4) in MAGIC
    except OSError:
        return False


def sign(path):
    r = subprocess.run(["codesign", "--force", "--sign", "-", "--timestamp=none", path],
                       capture_output=True, text=True)
    if r.returncode != 0:
        print("FAILED", path, r.stderr.strip(), file=sys.stderr)
    return r.returncode == 0


def main():
    root = os.path.abspath(sys.argv[1])
    jobs = int(sys.argv[sys.argv.index("--jobs") + 1]) if "--jobs" in sys.argv else 8
    machos, bundles = [], []
    for dirpath, dirnames, filenames in os.walk(root):
        for d in dirnames:
            p = os.path.join(dirpath, d)
            if d.endswith(BUNDLE_EXT) and not os.path.islink(p):
                bundles.append(p)
        for f in filenames:
            p = os.path.join(dirpath, f)
            if is_macho(p):
                machos.append(p)
    print(f"signing {len(machos)} binaries, {len(bundles)} nested bundles", flush=True)
    # Files in a bundle's Contents/MacOS/ share one signing scratch directory, so they go one at a time;
    # everything else (libraries, helpers) signs in parallel.
    serial = [p for p in machos if os.sep + "Contents" + os.sep + "MacOS" + os.sep in p]
    parallel = [p for p in machos if p not in set(serial)]
    with ThreadPoolExecutor(jobs) as ex:
        ok = all(ex.map(sign, parallel))
    for p in serial:
        ok = sign(p) and ok
    # deepest bundles first, then the root
    for b in sorted(bundles, key=lambda p: p.count(os.sep), reverse=True) + [root]:
        ok = sign(b) and ok
    if not ok:
        sys.exit(1)
    v = subprocess.run(["codesign", "--verify", "--deep", "--strict", root], capture_output=True, text=True)
    if v.returncode != 0:
        print("VERIFY FAILED:", v.stderr.strip(), file=sys.stderr)
        sys.exit(1)
    print("signed and verified:", root)


main()
