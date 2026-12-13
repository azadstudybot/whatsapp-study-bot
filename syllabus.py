"""UPSC सिविल सेवा सिलेबस (प्रारंभिक + मुख्य) - टॉपिक सूची और खोज।

The syllabus is kept as a structured topic list taken from the official UPSC
Civil Services Examination notice (Section III: Syllabi). Each topic carries the
official English text ("en") and a short Hindi label ("hi") for reading and for
matching against his books.
"""

import json
import os
import re

HERE = os.path.dirname(os.path.abspath(__file__))
PATH = os.path.join(HERE, "upsc_syllabus.json")

TOKEN_RE = re.compile(r"[\u0900-\u097F]+|[a-z]+|\d+")
STOP = set("""
का की के को से में पर और या तथा है हैं था थे थी हुआ हुई हुए यह वह ये वे जो कि तो भी
नहीं न ही एक इस उस इन उन अपने अपनी अपना कुछ कौन क्या कब कहाँ कैसे क्यों कितना
हो होता होती होते कर करना करते करता रहा रही रहे गया गई गए लिए बारे साथ
the a an of in on for to and or is are was were what which who how why when where etc
""".split())

_data = None


def _load():
    global _data
    if _data is None:
        try:
            with open(PATH, encoding="utf-8") as f:
                _data = json.load(f)
        except Exception as e:
            print("syllabus load error:", repr(e)[:200], flush=True)
            _data = {"papers": [], "source": "", "url": ""}
    return _data


def _terms(text):
    out = []
    for t in TOKEN_RE.findall((text or "").lower()):
        if len(t) < 2 or t in STOP:
            continue
        if t not in out:
            out.append(t)
    return out


def papers():
    return _load().get("papers") or []


def all_topics():
    out = []
    for p in papers():
        for t in p.get("topics") or []:
            item = dict(t)
            item["paper"] = p.get("paper")
            item["exam"] = p.get("exam")
            out.append(item)
    return out


def overview():
    lines = ["UPSC सिविल सेवा सिलेबस - %d टॉपिक" % len(all_topics())]
    for p in papers():
        lines.append("%s - %d टॉपिक" % (p.get("paper"), len(p.get("topics") or [])))
    lines.append("किसी टॉपिक के बारे में पूछिए: /syllabus लोक प्रशासन")
    lines.append("कौन से टॉपिक आपकी किताबों में हैं: /syllabus कवर")
    return "\n".join(lines)


def search(query, k=4):
    """Topics whose Hindi label or official text matches the query."""
    terms = _terms(query)
    if not terms:
        return []
    scored = []
    for t in all_topics():
        hi = (t.get("hi") or "").lower()
        en = (t.get("en") or "").lower()
        score = 0.0
        hit = 0
        for term in terms:
            if term in hi:
                score += 3.0
                hit += 1
            elif term in en:
                score += 1.0
                hit += 1
        if not score:
            continue
        if hit == 1 and len(terms) > 2:
            score *= 0.6
        scored.append((score, t))
    scored.sort(key=lambda x: -x[0])
    return [t for _, t in scored[:k]]


def coverage(paper_filter=None, min_score=8.0):
    """Which syllabus topics his indexed books and notes already cover."""
    try:
        import kb
    except Exception as e:
        print("coverage import error:", repr(e)[:200], flush=True)
        return None
    have, missing = [], []
    for t in all_topics():
        if paper_filter and paper_filter.lower() not in (t.get("paper") or "").lower():
            continue
        hits = kb.search(t.get("hi") or "", 1)
        if hits and hits[0]["score"] >= min_score:
            have.append((t, hits[0]))
        else:
            missing.append(t)
    return {"have": have, "missing": missing}


def coverage_text(paper_filter=None, limit=12):
    res = coverage(paper_filter)
    if res is None:
        return "किताबों का ज्ञान-कोष अभी नहीं खुल पाया।"
    have, missing = res["have"], res["missing"]
    total = len(have) + len(missing)
    lines = ["सिलेबस के %d टॉपिक में से लगभग %d टॉपिक पर आपकी किताबों या नोट्स में कुछ सामग्री दिख रही है। यह मोटा अनुमान है, पक्का नहीं।" % (total, len(have))]
    if missing:
        lines.append("")
        lines.append("जिन टॉपिक पर अभी सामग्री नहीं मिली:")
        for t in missing[:limit]:
            lines.append("- " + (t.get("hi") or "") + " (" + (t.get("paper") or "").split(" - ")[0] + ")")
        if len(missing) > limit:
            lines.append("- और %d टॉपिक" % (len(missing) - limit))
    lines.append("")
    lines.append("NCERT की किताबें जुड़ने पर यह गिनती बढ़ेगी।")
    return "\n".join(lines)


def topic_line(t):
    return "%s\n%s" % (t.get("paper") or "", t.get("hi") or "")
