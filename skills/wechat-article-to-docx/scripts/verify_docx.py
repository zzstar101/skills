#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""
Sanity-check generated .docx files before handing them to the user.

Checks, per file:
  1. the ZIP container is intact (`zipfile.testzip`)
  2. every `word/media/*` extension matches the real image format
     (a media part with an empty extension is what makes Word say
     "The file is corrupt and cannot be opened")
  3. every relationship target resolves to an existing part
  4. every part is covered by [Content_Types].xml
  5. no control characters below 0x20 inside <w:t> text nodes

Usage: python3 verify_docx.py <file-or-dir> [...]
Exit code 0 = all good, 1 = at least one problem.
"""
import io
import os
import re
import sys
import zipfile

from PIL import Image

EXT = {".png": "PNG", ".jpg": "JPEG", ".jpeg": "JPEG", ".gif": "GIF",
       ".bmp": "BMP", ".tif": "TIFF", ".tiff": "TIFF"}


def check(path):
    problems = []
    try:
        z = zipfile.ZipFile(path)
    except Exception as e:
        return [f"cannot open as zip: {e}"]
    bad = z.testzip()
    if bad:
        problems.append(f"corrupt zip member: {bad}")
    names = set(z.namelist())

    # [Content_Types].xml coverage
    ct = ""
    if "[Content_Types].xml" in names:
        ct = z.read("[Content_Types].xml").decode("utf-8", "ignore")
    defaults = set(re.findall(r'Extension="([^"]+)"', ct, re.I))
    overrides = set(re.findall(r'PartName="/([^"]+)"', ct, re.I))

    for name in names:
        if name.endswith("/") or name == "[Content_Types].xml":
            continue
        if name in overrides:
            continue
        base = os.path.basename(name)
        ext = base.rsplit(".", 1)[-1].lower() if "." in base else ""
        if not ext:
            problems.append(f"part has no extension: {name}")
            continue
        if ext not in {d.lower() for d in defaults}:
            problems.append(f"part not declared in [Content_Types].xml: {name}")

    # media extension vs real format
    for name in names:
        if not name.startswith("word/media/"):
            continue
        ext = os.path.splitext(name)[1].lower()
        if ext not in EXT:
            problems.append(f"media part has unsupported/missing extension: {name}")
            continue
        try:
            with Image.open(io.BytesIO(z.read(name))) as im:
                fmt = (im.format or "").upper()
        except Exception as e:
            problems.append(f"unreadable image {name}: {e}")
            continue
        if EXT[ext] != fmt:
            problems.append(f"extension/format mismatch: {name} is {fmt}")

    # relationships
    for name in names:
        if not name.endswith(".rels"):
            continue
        base = os.path.dirname(os.path.dirname(name))
        xml = z.read(name).decode("utf-8", "ignore")
        for target, mode in re.findall(r'Target="([^"]+)"(?:\s+TargetMode="([^"]+)")?', xml):
            if mode == "External" or target.startswith(("http:", "https:", "mailto:")):
                continue
            resolved = os.path.normpath(os.path.join(base, target)).lstrip("/")
            if resolved not in names:
                problems.append(f"relationship target missing: {name} -> {target}")

    # control characters in text
    for name in names:
        if re.match(r"word/(document|header\d*|footer\d*)\.xml$", name):
            xml = z.read(name).decode("utf-8", "ignore")
            for t in re.findall(r"<w:t[^>]*>(.*?)</w:t>", xml, re.S):
                if re.search(r"[\x00-\x08\x0b\x0c\x0e-\x1f]", t):
                    problems.append(f"control character in text of {name}")
                    break
    z.close()
    return problems


def main(argv):
    if any(a in ("-h", "--help") for a in argv):
        print("usage: verify_docx.py [FILE_OR_DIR ...]\n\n"
              "Check that .docx files are structurally valid and that every embedded\n"
              "media part has an extension matching its real image format.\n"
              "Defaults to the current directory.")
        return 0
    targets = []
    for a in argv or ["."]:
        if os.path.isdir(a):
            for root, _, files in os.walk(a):
                targets += [os.path.join(root, f) for f in files
                            if f.lower().endswith(".docx") and not f.startswith("~$")]
        else:
            targets.append(a)
    bad = 0
    for t in sorted(targets):
        probs = check(t)
        rel = os.path.relpath(t)
        if probs:
            bad += 1
            print(f"FAIL {rel}")
            for p in probs:
                print(f"     - {p}")
        else:
            print(f"ok   {rel}")
    print(f"\n{len(targets) - bad}/{len(targets)} file(s) passed")
    return 1 if bad else 0


if __name__ == "__main__":
    sys.exit(main(sys.argv[1:]))
