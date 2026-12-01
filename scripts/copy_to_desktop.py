#!/usr/bin/env python3
r"""Copy the edition's final decks and PDFs to Saad's Desktop root (Saad, 30 Nov 2026).

  python copy_to_desktop.py --folder <final decks folder> --edition 2026-11-30 [--email <EMAIL MB docx>] [--desktop <dir>]

Copies (never moves) "ANB Daily Market Watch - EN/AR" .pptx and .pdf from --folder to the Desktop
root, so the Desktop holds only the latest set. First, every older DMW deck or PDF on the Desktop
(the 4 names, or those names with a suffix) that differs from today's is MOVED into Desktop\Archive
(Saad, 30 Nov 2026). Nothing is ever deleted or overwritten: a name already taken in Archive gets
" - YYYYMMDD" (the old file's own date), then " (2)", " (3)" ... A byte-identical file is left alone.
Nothing else on the Desktop is touched. Prints one line per file; exits 1 if a final file is missing
(then nothing is archived or copied).

--email (Saad, 1 Dec 2026): also copy the sales email doc ("EMAIL MB YYYYMMDD.docx") to the Desktop
root, with the same handling: any older "EMAIL MB <date>.docx" on the Desktop is moved into Archive
first. A missing email doc does not hold back the decks: they are copied, then the script prints
MISSING for the email and exits 1.
"""
import argparse, filecmp, os, re, shutil, sys
from datetime import datetime

NAMES = [f"ANB Daily Market Watch - {l}.{x}" for x in ("pptx", "pdf") for l in ("EN", "AR")]
EMAIL = re.compile(r"^EMAIL MB \d{8}( - \d{8})?( \(\d+\))?\.docx$")
OLD = re.compile(r"^ANB Daily Market Watch - (EN|AR)( - \d{8})?( \(\d+\))?\.(pptx|pdf)$")


def desktop():
    if os.name == "nt":
        import ctypes
        buf = ctypes.create_unicode_buffer(260)
        if ctypes.windll.shell32.SHGetFolderPathW(None, 0x10, None, 0, buf) == 0:  # CSIDL_DESKTOPDIRECTORY
            return buf.value
    return os.path.join(os.path.expanduser("~"), "Desktop")


def free(dest, name, stamp):
    """A path in dest for name that is not taken: name, then name - stamp, then (2), (3) ..."""
    return target(dest, name, stamp)[0]


def target(dest, name, stamp):
    p = os.path.join(dest, name)
    if not os.path.exists(p):
        return p, "copied"
    stem, ext = os.path.splitext(name)
    base = f"{stem} - {stamp}"
    p, n = os.path.join(dest, base + ext), 2
    while os.path.exists(p):
        p, n = os.path.join(dest, f"{base} ({n}){ext}"), n + 1
    return p, "RENAMED"


def archive(folder, dest):
    arch = os.path.join(dest, "Archive")
    for name in sorted(os.listdir(dest)):
        p = os.path.join(dest, name)
        m = OLD.match(name)
        if not m or not os.path.isfile(p):
            continue
        plain = f"ANB Daily Market Watch - {m.group(1)}.{m.group(4)}"
        if name == plain and filecmp.cmp(os.path.join(folder, plain), p, shallow=False):
            continue                                   # today's file is already there
        os.makedirs(arch, exist_ok=True)
        stamp = datetime.fromtimestamp(os.path.getmtime(p)).strftime("%Y%m%d")
        to = free(arch, name, stamp)
        shutil.move(p, to)
        print(f"archived {p} -> {to}")


def archive_email(email, dest):
    arch = os.path.join(dest, "Archive")
    today = os.path.basename(email)
    for name in sorted(os.listdir(dest)):
        p = os.path.join(dest, name)
        if not EMAIL.match(name) or not os.path.isfile(p):
            continue
        if name == today and filecmp.cmp(email, p, shallow=False):
            continue                                   # today's email is already there
        os.makedirs(arch, exist_ok=True)
        stamp = datetime.fromtimestamp(os.path.getmtime(p)).strftime("%Y%m%d")
        to = free(arch, name, stamp)
        shutil.move(p, to)
        print(f"archived {p} -> {to}")


def copy_one(src, dest, name, stamp):
    same = os.path.join(dest, name)
    if os.path.isfile(same) and filecmp.cmp(src, same, shallow=False):
        print(f"same    {same}"); return
    p, how = target(dest, name, stamp)
    shutil.copy2(src, p)
    print(f"{how:7} {p}  {os.path.getsize(p):,} bytes")


def run(folder, edition, dest, email=None):
    stamp = edition.replace("-", "")
    missing = [n for n in NAMES if not os.path.isfile(os.path.join(folder, n))]
    for n in missing:
        print(f"MISSING {os.path.join(folder, n)}")
    if missing:
        return 1
    archive(folder, dest)
    for name in NAMES:
        copy_one(os.path.join(folder, name), dest, name, stamp)
    if email is None:
        return 0
    if not os.path.isfile(email):
        print(f"MISSING {email}")
        return 1
    archive_email(email, dest)
    copy_one(email, dest, os.path.basename(email), stamp)
    return 0


def main(argv=None):
    ap = argparse.ArgumentParser()
    ap.add_argument("--folder", required=True); ap.add_argument("--edition", required=True)
    ap.add_argument("--email"); ap.add_argument("--desktop")
    a = ap.parse_args(argv)
    return run(a.folder, a.edition, a.desktop or desktop(), a.email)


if __name__ == "__main__":
    sys.exit(main())
