#!/usr/bin/env python3
"""eGyanKosh (IGNOU) से पाठ्य सामग्री उतारकर शब्द-सूचकांक के लिए तैयार करता है।

Crawl a course on egyankosh.ac.in (IGNOU's open repository), download its unit
PDFs, and write the extracted text as a JSON list of {title, course, unit, text}
into /tmp/ignou/<course>.json.

  python3 fetch_ignou.py 123456789/57989 [more handles...]

The site's TLS chain is incomplete, so requests use verify=False.
"""
import json
import os
import re
import sys
from concurrent.futures import ThreadPoolExecutor
import html
import subprocess
import urllib.request
import ssl

BASE = "https://egyankosh.ac.in"
OUT = "/tmp/ignou"
CTX = ssl.create_default_context()
CTX.check_hostname = False
CTX.verify_mode = ssl.CERT_NONE
UA = {"User-Agent": "Mozilla/5.0"}


def get(url, timeout=60):
    req = urllib.request.Request(url, headers=UA)
    with urllib.request.urlopen(req, timeout=timeout, context=CTX) as r:
        return r.read()


def links(h):
    out = []
    for u, t in re.findall(r'href="(/handle/[^"]+)"[^>]*>\s*([^<]{2,200})\s*</a>', h):
        t = html.unescape(re.sub(r"\s+", " ", t)).strip()
        if "simple-search" in u or not t:
            continue
        out.append((u, t))
    return out


def page_title(h):
    m = re.search(r"<title>eGyanKosh:\s*(.*?)</title>", h, re.S)
    return html.unescape(re.sub(r"\s+", " ", m.group(1))).strip() if m else ""


UNIT_RE = re.compile(r"^(इकाई|Unit|UNIT|यूनिट)", re.I)
BLOCK_RE = re.compile(r"^(खण्ड|खंड|Block|BLOCK|भाग)", re.I)


def fetch_units(course_handle):
    """Course page -> block pages -> unit pages -> PDF url."""
    out = []
    try:
        h = get(BASE + "/handle/" + course_handle).decode("utf-8", "replace")
    except Exception as e:
        print("  ! course fetch failed", repr(e)[:100], flush=True)
        return out
    cand = [(u, t) for u, t in links(h) if BLOCK_RE.match(t) or UNIT_RE.match(t)]
    if not cand:
        cand = [(u, t) for u, t in links(h) if not re.match(r"^(Levels|\d\d\.)", t)]
    print("   blocks/units on course page:", len(cand), flush=True)
    for u, t in cand:
        handle = u[len("/handle/"):]
        try:
            ph = get(BASE + "/handle/" + handle).decode("utf-8", "replace")
        except Exception as e:
            print("  ! page fetch failed", handle, repr(e)[:80], flush=True)
            continue
        pdfs = re.findall(r'href="(/bitstream/[^"]+\.pdf)"', ph, re.I)
        if pdfs:
            out.append((handle, page_title(ph), BASE + pdfs[0]))
            continue
        subs = [(su, st) for su, st in links(ph) if UNIT_RE.match(st)]
        print("     block", t[:40], "->", len(subs), "units", flush=True)
        for su, st in subs:
            sh = su[len("/handle/"):]
            try:
                uh = get(BASE + "/handle/" + sh).decode("utf-8", "replace")
            except Exception as e:
                print("  ! unit fetch failed", sh, repr(e)[:80], flush=True)
                continue
            up = re.findall(r'href="(/bitstream/[^"]+\.pdf)"', uh, re.I)
            if up:
                out.append((sh, page_title(uh), BASE + up[0]))
    return out


def main():
    os.makedirs(OUT, exist_ok=True)
    for handle in sys.argv[1:]:
        print("== course", handle, flush=True)
        try:
            ctitle = page_title(get(BASE + "/handle/" + handle).decode("utf-8", "replace"))
        except Exception:
            ctitle = handle
        units = fetch_units(handle)
        print("   units:", len(units), flush=True)
        def one(unit):
            uh, title, pdf = unit
            try:
                data = get(pdf, timeout=120)
            except Exception as e:
                print("   ! download failed", uh, repr(e)[:100], flush=True)
                return None
            p = os.path.join(OUT, "%s.pdf" % uh.replace("/", "_"))
            with open(p, "wb") as f:
                f.write(data)
            txt = subprocess.run(["pdftotext", "-enc", "UTF-8", p, "-"],
                                 capture_output=True).stdout.decode("utf-8", "replace")
            os.remove(p)
            print("   +", title[:60], len(txt), "chars", flush=True)
            return {"title": title, "handle": uh, "text": txt}

        with ThreadPoolExecutor(max_workers=6) as ex:
            items = [r for r in ex.map(one, units) if r]
        name = handle.replace("/", "_")
        with open(os.path.join(OUT, name + ".json"), "w", encoding="utf-8") as f:
            json.dump({"course": ctitle, "handle": handle, "units": items}, f, ensure_ascii=False)
        print("   saved %d units, %d chars" % (len(items), sum(len(i["text"]) for i in items)), flush=True)


if __name__ == "__main__":
    main()
