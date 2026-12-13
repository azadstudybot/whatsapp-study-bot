"""सुनो पढ़ो ज्ञान-कोष (knowledge base) - आज़ाद की अपनी किताबों और नोट्स से जवाब।

Retrieval over his own books and notes. The index is a small gzipped JSON file
built from the PDF books and the exported Google Docs notes; nothing here needs
an embedding model or a network call, so it fits the free Render plan.
"""

import gzip
import json
import math
import os
import re
import threading

KB_PATH = os.path.join(os.path.dirname(os.path.abspath(__file__)), "kb_index.json.gz")

STOP = set("""
का की के को से में पर और या तथा है हैं था थे थी हुआ हुई हुए यह वह ये वे जो कि तो भी
नहीं न ही एक इस उस इन उन अपने अपनी अपना कुछ कौन क्या कब कहाँ कैसे क्यों कितना
हो होता होती होते कर करना करते करता रहा रही रहे गया गई गए लिए बारे साथ
the a an of in on for to and or is are was were what which who how why when where
""".split())

TOKEN_RE = re.compile(r"[\u0900-\u097F]+|[a-z]+|\d+")

# छोटे रूप जो किताबों में हिंदी शब्दों में लिखे हैं (LCM -> लघुत्तम, आदि)
EXPAND = {
    "lcm": ["लघुत्तम", "समापवर्त्य"],
    "hcf": ["महत्तम", "समापवर्तक"],
    "gcd": ["महत्तम"],
    "average": ["औसत"],
    "percentage": ["प्रतिशत"],
    "ratio": ["अनुपात"],
    "profit": ["लाभ"],
    "loss": ["हानि"],
    "interest": ["ब्याज"],
    "constitution": ["संविधान"],
    "president": ["राष्ट्रपति"],
    "parliament": ["संसद"],
    "judiciary": ["न्यायपालिका"],
    "legislature": ["विधायिका"],
    "executive": ["कार्यपालक"],
    "amendment": ["संशोधन"],
    "panchayat": ["पंचायत"],
    "budget": ["बजट"],
    "audit": ["लेखा", "परीक्षा"],
    "federalism": ["संघवाद"],
    "nationalism": ["राष्ट्रवाद"],
    "socialism": ["समाजवाद"],
    "capitalism": ["पूंजीवाद"],
    "democracy": ["लोकतंत्र"],
    "colonialism": ["उपनिवेशवाद"],
    "decolonization": ["विउपनिवेशीकरण"],
    "administration": ["प्रशासन"],
    "leadership": ["नेतृत्व"],
    "motivation": ["अभिप्रेरणा"],
    "communication": ["संचार"],
    "referendum": ["जनमत"],
    "plebiscite": ["जनमत"],
    "gst": ["वस्तु", "सेवा", "कर"],
    "rbi": ["भारतीय", "रिज़र्व", "बैंक"],
    "supreme": ["सर्वोच्च"],
    "court": ["न्यायालय"],
}

_lock = threading.Lock()
_state = {"loaded": False, "docs": [], "text": [], "docidx": [], "ltext": [], "ltitle": []}


def _load():
    if _state["loaded"]:
        return
    with _lock:
        if _state["loaded"]:
            return
        try:
            with gzip.open(KB_PATH, "rt", encoding="utf-8") as f:
                data = json.load(f)
            docs = data.get("docs") or []
            chunks = data.get("chunks") or []
            text = [c[1] for c in chunks]
            _state["docs"] = docs
            _state["text"] = text
            _state["docidx"] = [c[0] for c in chunks]
            _state["ltext"] = [t.lower() for t in text]
            _state["ltitle"] = [str(d.get("t") or "").lower() for d in docs]
            print("kb loaded: %d chunks, %d docs" % (len(text), len(docs)), flush=True)
        except Exception as e:
            print("kb load error:", repr(e)[:200], flush=True)
        _state["loaded"] = True


def _terms(query, limit=14):
    out = []
    for t in TOKEN_RE.findall((query or "").lower()):
        if len(t) < 2 or t in STOP:
            continue
        if t not in out:
            out.append(t)
        for extra in EXPAND.get(t, ()):
            if extra not in out:
                out.append(extra)
    return out[:limit]


def search(query, k=5, max_per_doc=2):
    """Return the best matching passages from his books and notes."""
    _load()
    texts = _state["ltext"]
    if not texts:
        return []
    terms = _terms(query)
    if not terms:
        return []
    n = len(texts)
    df = [sum(1 for s in texts if t in s) for t in terms]
    idf = [math.log(1.0 + n / (1.0 + d)) for d in df]
    docidx = _state["docidx"]
    ltitle = _state["ltitle"]
    scored = []
    for i, s in enumerate(texts):
        score = 0.0
        hit = 0
        for t, w in zip(terms, idf):
            tf = s.count(t)
            if tf:
                hit += 1
                score += w * (tf / (tf + 1.2))
        if not score:
            continue
        di = docidx[i]
        title = ltitle[di] if di < len(ltitle) else ""
        for t, w in zip(terms, idf):
            if t in title:
                score += 0.7 * w
        score /= (0.6 + 0.4 * len(s) / 850.0)
        if hit == 1 and len(terms) > 2:
            score *= 0.55
        scored.append((score, i))
    if not scored:
        return []
    scored.sort(reverse=True)
    best = scored[0][0]
    out = []
    per_doc = {}
    for score, i in scored:
        if len(out) >= k or score < best * 0.30:
            break
        di = docidx[i]
        if per_doc.get(di, 0) >= max_per_doc:
            continue
        per_doc[di] = per_doc.get(di, 0) + 1
        d = _state["docs"][di] if di < len(_state["docs"]) else {}
        out.append({
            "text": _state["text"][i],
            "title": d.get("t") or "",
            "source": d.get("s") or "",
            "kind": d.get("k") or "",
            "place": d.get("p"),
            "score": round(score, 3),
        })
    return out


def stats():
    _load()
    books = []
    notes = {}
    for d in _state["docs"]:
        if d.get("k") == "book":
            if d.get("t") not in books:
                books.append(d.get("t"))
        else:
            s = d.get("s") or ""
            notes[s] = notes.get(s, 0) + 1
    return {"chunks": len(_state["text"]), "books": books, "notes": notes}


def label(item):
    """Human label for a hit, e.g. 'DSSSB MTS - सामान्य जागरूकता भाग 1, पेज 12'."""
    if not item:
        return ""
    title = item.get("title") or ""
    src = item.get("source") or ""
    place = item.get("place")
    if item.get("kind") == "book":
        tail = ("पेज %s" % place) if place else ""
    else:
        tail = "" if "इकाई" in title else (("इकाई %s" % place) if place else "")
    head = title if not src or title.startswith(src) else ("%s - %s" % (src, title))
    return (head + (", " + tail if tail else "")).strip(", ")


def context_block(hits, limit_chars=4200):
    """Build the Hindi context block that goes in front of the question."""
    if not hits:
        return ""
    parts = []
    used = 0
    for i, h in enumerate(hits, 1):
        t = re.sub(r"\s+", " ", h.get("text") or "").strip()
        if not t:
            continue
        chunk = "[%d] %s\n%s" % (i, label(h), t)
        if used + len(chunk) > limit_chars:
            break
        parts.append(chunk)
        used += len(chunk)
    return "\n\n".join(parts)
