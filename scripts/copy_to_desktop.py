#!/usr/bin/env python3
"""Copy the edition's final decks and PDFs to Saad's Desktop root (Saad, 30 Nov 2026).

  python copy_to_desktop.py --folder <final decks folder> --edition 2026-11-30 [--desktop <dir>]

Copies (never moves) "ANB Daily Market Watch - EN/AR" .pptx and .pdf from --folder to the Desktop
root. Never touches anything else on the Desktop (the Archive folder stays as it is). A file of the
same name that is byte-identical is left alone; a different one is never overwritten: the copy
gets the suffix " - YYYYMMDD" (then " (2)", " (3)" ...) and the line says RENAMED.
Prints one line per file and exits 1 if a final file is missing.
"""
import argparse, filecmp, os, shutil, sys

NAMES = [f"ANB Daily Market Watch - {l}.{x}" for x in ("pptx", "pdf") for l in ("EN", "AR")]


def desktop():
    if os.name == "nt":
        import ctypes
        buf = ctypes.create_unicode_buffer(260)
        if ctypes.windll.shell32.SHGetFolderPathW(None, 0x10, None, 0, buf) == 0:  # CSIDL_DESKTOPDIRECTORY
            return buf.value
    return os.path.join(os.path.expanduser("~"), "Desktop")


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


def run(folder, edition, dest):
    stamp, missing = edition.replace("-", ""), 0
    for name in NAMES:
        src = os.path.join(folder, name)
        if not os.path.isfile(src):
            print(f"MISSING {src}"); missing += 1; continue
        same = os.path.join(dest, name)
        if os.path.isfile(same) and filecmp.cmp(src, same, shallow=False):
            print(f"same    {same}"); continue
        p, how = target(dest, name, stamp)
        shutil.copy2(src, p)
        print(f"{how:7} {p}  {os.path.getsize(p):,} bytes")
    return 1 if missing else 0


def main(argv=None):
    ap = argparse.ArgumentParser()
    ap.add_argument("--folder", required=True); ap.add_argument("--edition", required=True)
    ap.add_argument("--desktop")
    a = ap.parse_args(argv)
    return run(a.folder, a.edition, a.desktop or desktop())


if __name__ == "__main__":
    sys.exit(main())
