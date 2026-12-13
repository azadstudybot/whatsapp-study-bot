#!/usr/bin/env python3
"""सुनो पढ़ो knowledge base बनाने वाला स्क्रिप्ट।

Rebuild kb_index.json.gz from Azad's own material:

  python3 build_kb.py <source-dir>

<source-dir> must hold the files named in kb_manifest.json - the PDF books
(DSSSB MTS, SSC MTS) and the university notes exported as .txt - plus
pdftotext (poppler-utils) on the machine.

Each manifest entry: {file, title, source, kind, place?}.
  kind "book"  - a PDF; text is split page by page so answers can cite a page.
  kind "notes" - a plain-text export of one unit; "place" is the unit number.
"""

import gzip
import json
import os
import re
import subprocess
import sys

HERE = os.path.dirname(os.path.abspath(__file__))
OUT = os.path.join(HERE, "kb_index.json.gz")


def clean(t):
    t = t.replace("\ufeff", "").replace("\u00ad", "")
    t = re.sub(r"[ \t\u00a0]+", " ", t)
    return re.sub(r"\n{3,}", "\n\n", t).strip()


def chunk_blocks(blocks, size=850, overlap=120):
    chunks = []
    cur = ""
    for b in blocks:
        if len(b) > size:
            for p in re.split(r"(?<=[।!?\.])\s+", b):
                p = p.strip()
                if not p:
                    continue
                if len(cur) + len(p) + 1 <= size:
                    cur = (cur + " " + p).strip()
                else:
                    if cur:
                        chunks.append(cur)
                    while len(p) > size:
                        cut = p.rfind(" ", 0, size)
                        cut = cut if cut > size // 2 else size
                        chunks.append(p[:cut].strip())
                        p = p[cut:].strip()
                    cur = p
            continue
        if len(cur) + len(b) + 1 <= size:
            cur = (cur + " " + b).strip()
        else:
            if cur:
                chunks.append(cur)
            cur = b
    if cur:
        chunks.append(cur)
    out, prev = [], ""
    for c in chunks:
        out.append((prev + " " + c).strip() if prev else c)
        prev = c[-overlap:]
    return [c for c in out if len(c) > 80]


def add(docs, chunks, title, source, kind, place, text):
    blocks = [l.strip() for l in text.split("\n") if l.strip()]
    for c in chunk_blocks(blocks):
        docs.append({"t": title, "s": source, "k": kind, "p": place})
        chunks.append([len(docs) - 1, c])


def main():
    src = sys.argv[1] if len(sys.argv) > 1 else "/downloads"
    man = json.load(open(os.path.join(HERE, "kb_manifest.json"), encoding="utf-8"))
    docs, chunks = [], []
    for item in man:
        path = os.path.join(src, item["file"])
        if not os.path.exists(path):
            print("missing:", path, file=sys.stderr)
            continue
        if item["kind"] == "book":
            raw = subprocess.run(["pdftotext", "-enc", "UTF-8", path, "-"],
                                 capture_output=True).stdout.decode("utf-8", "replace")
            for pno, page in enumerate(raw.split("\f"), 1):
                page = clean(page)
                if len(page) >= 40:
                    add(docs, chunks, item["title"], item["source"], "book", pno, page)
        else:
            text = clean(open(path, encoding="utf-8", errors="replace").read())
            add(docs, chunks, item["title"], item["source"], "notes", item.get("place"), text)
    with gzip.open(OUT, "wt", encoding="utf-8", compresslevel=9) as f:
        json.dump({"docs": docs, "chunks": chunks}, f, ensure_ascii=False, separators=(",", ":"))
    print("chunks:", len(chunks), "chars:", sum(len(c) for _, c in chunks),
          "gz bytes:", os.path.getsize(OUT))


if __name__ == "__main__":
    main()


def build_ignou(src_dir, out_path):
    """eGyanKosh unit texts -> one extra index shard."""
    import glob
    docs, chunks = [], []
    total = 0
    for path in sorted(glob.glob(os.path.join(src_dir, "*.json"))):
        try:
            data = json.load(open(path, encoding="utf-8"))
        except Exception:
            continue
        if isinstance(data, list):
            data = {"course": os.path.basename(path), "units": data}
        course = data.get("course") or os.path.basename(path)
        for unit in data.get("units") or []:
            text = clean(unit.get("text") or "")
            if len(text) < 500:
                continue
            total += len(text)
            add(docs, chunks, "%s - %s" % (course, unit.get("title") or ""), course, "ignou", None, text)
    with gzip.open(out_path, "wt", encoding="utf-8", compresslevel=9) as f:
        json.dump({"docs": docs, "chunks": chunks}, f, ensure_ascii=False, separators=(",", ":"))
    print("ignou shard: %d chunks, %d chars, %d gz bytes" % (len(chunks), total, os.path.getsize(out_path)))
