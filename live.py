"""इंटरनेट से ताज़ा और विस्तृत जवाब।

Google Search grounding इस खाते के मुफ़्त स्तर पर काम नहीं करता (Gemini 3
पर 0 अनुरोध प्रति दिन, और 2.x मॉडल नए उपयोगकर्ताओं को बंद हैं), इसलिए खोज
सीधे यहाँ से होती है: Google News RSS और विकिपीडिया। मॉडल उसी सामग्री से
विस्तृत हिंदी जवाब लिखता है।

आज़ाद का निर्देश: जवाब में किसी स्रोत, वेबसाइट, किताब या लिंक का नाम नहीं
आना चाहिए, और यह भी नहीं कहना कि जानकारी कहाँ से ली जा सकती है। सिर्फ़ काम
की बात, विस्तार से।
"""

import datetime
import re
import time
import urllib.parse

import requests

UA = "AzadStudyBot/1.0 (personal study assistant; contact azkumar4444@gmail.com)"
TIMEOUT = 12

BASE_RULES = """
आप आज़ाद के सहायक हैं। वह पूर्ण दृष्टिबाधित हैं और स्क्रीन रीडर से पढ़ते हैं, इसलिए सरल हिंदी में छोटे वाक्य लिखिए।

सबसे ज़रूरी नियम: जवाब में किसी स्रोत, वेबसाइट, अखबार, किताब, लेखक, संस्था या लिंक का नाम कभी मत लिखिए। "स्रोत:", "साभार", "यहाँ से देखें", "इस वेबसाइट पर" जैसी कोई बात मत लिखिए। सिर्फ़ काम की जानकारी लिखिए, जैसे कोई शिक्षक समझाता है।
तालिका, तारे, हैश, इमोजी और कड़ियाँ न लगाइए।
जवाब विस्तृत हो: दो-तीन छोटे पैराग्राफ या ज़रूरत हो तो उससे ज़्यादा। हर वाक्य सीधा और साफ़।
जो जानकारी नीचे दी गई सामग्री में नहीं है, उसे पक्का तथ्य बनाकर मत लिखिए।
"""

CURRENT_SYSTEM = BASE_RULES + """
यह सवाल आज की ताज़ा जानकारी का है।
1. सिर्फ़ नीचे दी गई खोज में जो मिला है वही लिखिए। याद से कोई तारीख, वैकेंसी, संख्या या नाम न लिखिए।
2. नौकरी, भर्ती, आवेदन की अंतिम तिथि, परीक्षा तिथि और रिज़ल्ट में तारीख पूरी लिखिए।
3. सुर्खियों में जो पद-संख्या, तारीख, दाम या आंकड़े साफ़ दिए हैं, उन्हें जवाब में ज़रूर लिखिए - उन्हें छोड़िए मत। हर आंकड़े के साथ उस खबर की तारीख भी लिखिए। अगर दो खबरों में अलग-अलग आंकड़े हैं तो दोनों को उनकी तारीख के साथ लिखिए।
4. अगर सवाल इस हफ्ते की खबरों का है तो पाँच से सात मुख्य खबरें लिखिए। हर खबर को उसके विषय के नाम से शुरू कीजिए, जैसे "शिक्षा:", "रक्षा:", "राजनीति:", "अर्थव्यवस्था:", "खेल:" - "पहली खबर", "दूसरी खबर" जैसा मत लिखिए। हर खबर दो-तीन वाक्य में, उसकी तारीख के साथ। सिर्फ़ नई खबरें लीजिए, पुरानी क्विज़ या पुराने महीने की बातें मत लिखिए। राशिफल, ज्योतिष और मौसम की बातें मत लिखिए।
5. जो बात खोज में नहीं मिली उसे अंदाज़े से मत लिखिए। अगर कोई पक्का आंकड़ा न मिले तो साफ़ लिखिए: "आज की जाँच में इसका पक्का आंकड़ा नहीं मिला।"
6. जवाब के अंत में एक पंक्ति: जाँच की तारीख: <आज की तारीख>।
"""

DETAIL_SYSTEM = BASE_RULES + """
यह सवाल पढ़ाई या सामान्य जानकारी का है।
1. नीचे आज़ाद की किताबों के अंश (अगर हैं) और इंटरनेट से मिली सामग्री दी गई है। पहले किताबों के अंशों से जवाब की बुनियाद बनाइए, फिर बाकी सामग्री से उसे पूरा और विस्तृत कीजिए।
2. उदाहरण देकर समझाइए। जो बात सामग्री में नहीं है उसे उदाहरण के रूप में ही कहिए, तथ्य की तरह नहीं।
3. अगर सवाल का जवाब कहीं न मिले तो साफ़ लिखिए कि इस बार सामग्री नहीं मिली।
"""

CURRENT_WORDS = [
    "नौकरी", "नौकरियाँ", "नौकरियां", "भर्ती", "भर्तियाँ", "भर्तियां", "वैकेंसी", "vacancy",
    "आवेदन", "अंतिम तिथि", "आखिरी तारीख", "last date", "आवेदन तिथि", "परीक्षा तिथि",
    "एडमिट कार्ड", "admit card", "रिज़ल्ट", "रिजल्ट", "result", "परिणाम", "उत्तर कुंजी",
    "answer key", "सिलेबस जारी", "अधिसूचना", "notification", "समसामयिक", "current affairs",
    "ताज़ा खबर", "ताजा खबर", "आज की खबर", "आज का", "इस हफ्ते", "इस हफ़्ते", "इस महीने",
    "कल का", "latest news", "news", "खबर", "करंट अफेयर्स", "करेंट अफेयर्स", "अपडेट",
    "योजना कब", "कब तक", "तारीख बताओ", "कौन सी भर्ती", "कौन सी नौकरी",
    "भाव", "रेट", "दाम", "price", "rate", "मौसम", "weather", "आज क्या", "अभी क्या",
    "सोना", "चांदी", "पेट्रोल", "डीजल", "शेयर बाजार", "सेंसेक्स", "निफ्टी",
]


CURRENT_WORDS += ["aaj", "aaj ka", "aaj ki", "abhi", "aaj kya", "khabar", "khabren",
                  "taza khabar", "taaza khabar", "latest", "nayi vacancy", "nayi bharti",
                  "kab aayegi", "kab aayenge", "rate kya", "price kya", "date kya hai",
                  "is hafte", "is mahine", "naya notification"]

DATE_WORDS = ["आज कौन सी तारीख", "आज कौन-सी तारीख", "आज की तारीख", "आज क्या तारीख",
              "आज कौन सा दिन", "आज कौन-सा दिन", "आज क्या दिन", "आज का दिन", "आज दिन क्या",
              "तारीख क्या है", "आज की डेट", "date kya", "aaj ki tareekh", "aaj kaun si tarikh",
              "aaj kaun sa din", "aaj ka din"]

DAYS_HI = ["सोमवार", "मंगलवार", "बुधवार", "गुरुवार", "शुक्रवार", "शनिवार", "रविवार"]


def is_date_question(text):
    low = (text or "").strip().lower()
    if not low or len(low) > 40:
        return False
    return any(w in low for w in DATE_WORDS)


def date_answer():
    now = datetime.datetime.utcnow() + datetime.timedelta(hours=5, minutes=30)
    return "आज %s, %d %s %d है।" % (DAYS_HI[now.weekday()], now.day, MONTHS_HI[now.month - 1], now.year)


CURRENT_AFFAIRS_WORDS = ["करेंट अफेयर्स", "करंट अफेयर्स", "current affairs", "समसामयिक",
                         "इस हफ्ते", "इस हफ़्ते", "इस महीने", "ताज़ा खबर", "ताजा खबर",
                         "आज की खबर", "मुख्य खबर", "बड़ी खबर", "खबरें", "ताज़ी खबरें",
                         "taaza khabar", "taza khabar", "aaj ki khabar", "aaj ki khabren",
                         "aaj ki news", "mukhya khabar", "badi khabar", "today news",
                         "top news", "latest news", "news headlines", "headlines",
                         "breaking news", "main headlines"]


def is_current_affairs(text):
    """क्या यह सवाल इस हफ्ते की खबरों के बारे में है?"""
    low = (text or "").lower()
    return any(w in low for w in CURRENT_AFFAIRS_WORDS)


def is_current_question(text):
    """क्या यह सवाल आज की ताज़ा जानकारी माँगता है?"""
    if not text:
        return False
    low = text.lower()
    return any(w in low for w in CURRENT_WORDS)


def today_ist():
    now = datetime.datetime.utcnow() + datetime.timedelta(hours=5, minutes=30)
    return now.strftime("%d-%m-%Y")


def _clean(t):
    t = re.sub(r"<[^>]+>", "", t or "")
    t = (t.replace("&amp;", "&").replace("&quot;", '"').replace("&#39;", "'")
         .replace("&lt;", "<").replace("&gt;", ">").replace("&nbsp;", " "))
    return re.sub(r"\s+", " ", t).strip()


def _pub_dt(txt):
    """खबर की तारीख को समय में बदलिए।"""
    try:
        from email.utils import parsedate_to_datetime
        dt = parsedate_to_datetime(txt)
        return dt.replace(tzinfo=None)
    except Exception:
        return None


def news_items(query, limit=10, max_age_days=None, lang="hi"):
    """Google News RSS से ताज़ा खबरें - नई पहले, पुरानी छाँटकर।
    lang="hi" हिंदी संस्करण, lang="en" अंग्रेज़ी संस्करण - अंग्रेज़ी और रोमन सवालों के लिए।"""
    url = ("https://news.google.com/rss/search?q=" + urllib.parse.quote(query) +
           "&hl=" + lang + "&gl=IN&ceid=IN:" + lang)
    try:
        r = requests.get(url, headers={"User-Agent": UA}, timeout=TIMEOUT)
        if r.status_code != 200:
            return []
        now = datetime.datetime.utcnow()
        out = []
        for item in re.findall(r"<item>(.*?)</item>", r.text, re.S):
            title = re.search(r"<title>(.*?)</title>", item, re.S)
            pub = re.search(r"<pubDate>(.*?)</pubDate>", item, re.S)
            desc = re.search(r"<description>(.*?)</description>", item, re.S)
            dt = _pub_dt(_clean(pub.group(1) if pub else ""))
            if max_age_days is not None:
                if dt is None:
                    continue
                if (now - dt).days > max_age_days:
                    continue
            out.append({
                "title": _clean(title.group(1) if title else ""),
                "date": _clean(pub.group(1) if pub else ""),
                "desc": _clean(desc.group(1) if desc else "")[:400],
                "ts": dt,
            })
        NOISE = ("राशिफल", "राशि", "ज्योतिष", "वास्तु", "पंचांग", "मुहूर्त", "लकी नंबर")
        out = [x for x in out if x["title"] and not any(w in x["title"] for w in NOISE)]
        out.sort(key=lambda x: (x["ts"] or datetime.datetime.min), reverse=True)
        return out[:limit]
    except Exception as e:
        print("news fetch error", repr(e)[:160], flush=True)
        return []


def wiki_pages(query, limit=3, chars=2800):
    """विकिपीडिया (हिंदी, फिर अंग्रेज़ी) से विस्तृत सामग्री।"""
    out = []
    for lang in ("hi", "en"):
        try:
            s = requests.get(
                "https://%s.wikipedia.org/w/api.php" % lang,
                params={"action": "query", "list": "search", "srsearch": query,
                        "format": "json", "srlimit": limit},
                headers={"User-Agent": UA}, timeout=TIMEOUT)
            if s.status_code != 200:
                continue
            titles = [x["title"] for x in s.json().get("query", {}).get("search", [])]
        except Exception as e:
            print("wiki search error", lang, repr(e)[:120], flush=True)
            continue
        for t in titles[:limit]:
            try:
                e = requests.get(
                    "https://%s.wikipedia.org/w/api.php" % lang,
                    params={"action": "query", "prop": "extracts", "explaintext": 1,
                            "titles": t, "format": "json", "redirects": 1},
                    headers={"User-Agent": UA}, timeout=TIMEOUT)
                if e.status_code != 200:
                    continue
                for _, p in e.json().get("query", {}).get("pages", {}).items():
                    txt = (p.get("extract") or "").strip()
                    if len(txt) > 200:
                        out.append({"title": p.get("title") or t, "text": txt[:chars]})
            except Exception as ex:
                print("wiki extract error", lang, repr(ex)[:120], flush=True)
        if out:
            break
    return out


MONTHS_HI = ["जनवरी", "फरवरी", "मार्च", "अप्रैल", "मई", "जून", "जुलाई", "अगस्त",
             "सितंबर", "अक्टूबर", "नवंबर", "दिसंबर"]


_CACHE = {}


def research(query, want_news=None):
    if want_news is None:
        want_news = is_current_question(query)
    ck = ((query or "").strip().lower(), bool(want_news))
    hit = _CACHE.get(ck)
    if hit and (time.time() - hit[0]) < 600:
        return hit[1]
    news = []
    if want_news:
        if is_current_affairs(query):
            # इस हफ्ते की असली खबरें - पुरानी क्विज़ पोस्ट नहीं
            now = datetime.datetime.utcnow() + datetime.timedelta(hours=5, minutes=30)
            mon = MONTHS_HI[now.month - 1]
            queries = ["करेंट अफेयर्स %d %s %d" % (now.day, mon, now.year),
                       "महत्वपूर्ण खबरें %s %d" % (mon, now.year),
                       "आज की मुख्य खबरें भारत"]
            seen = set()
            for q in queries:
                for n in news_items(q, limit=8, max_age_days=8):
                    key = n["title"][:60]
                    if key in seen:
                        continue
                    seen.add(key)
                    news.append(n)
            news.sort(key=lambda x: (x.get("ts") or datetime.datetime.min), reverse=True)
            news = news[:12]
        else:
            news = news_items(query, limit=10, max_age_days=60)
            if re.search(r"[A-Za-z]", query or ""):
                _seen = set(x["title"][:60] for x in news)
                for n in news_items(query, limit=6, max_age_days=60, lang="en"):
                    k = n["title"][:60]
                    if k in _seen:
                        continue
                    _seen.add(k)
                    news.append(n)
                news.sort(key=lambda x: (x.get("ts") or datetime.datetime.min), reverse=True)
                news = news[:12]
    pages = wiki_pages(query, limit=2 if want_news else 3)
    out = {"news": news, "wiki": pages, "current": bool(want_news)}
    _CACHE[ck] = (time.time(), out)
    if len(_CACHE) > 60:
        for k in list(_CACHE)[:20]:
            _CACHE.pop(k, None)
    return out


def _material(res):
    parts = []
    if res["news"]:
        parts.append("ताज़ा खबरों की सुर्खियाँ:")
        for n in res["news"]:
            line = "- %s (%s)" % (n["title"], n["date"])
            if n.get("desc"):
                line += " :: " + n["desc"]
            parts.append(line)
    for p in res["wiki"]:
        parts.append("जानकारी (%s):\n%s" % (p["title"], p["text"]))
    return "\n".join(parts)


def build_prompt(query, res, kb_block=None):
    sys_rule = CURRENT_SYSTEM if res["current"] else DETAIL_SYSTEM
    chunks = [sys_rule, "आज की तारीख: " + today_ist()]
    if kb_block:
        chunks.append("किताबों से अंश:\n" + kb_block)
    mat = _material(res)
    chunks.append(("खोज में मिली सामग्री:\n" + mat) if mat else "इस बार कोई सामग्री नहीं मिली।")
    chunks.append("सवाल: " + query)
    chunks.append("अब ऊपर दिए नियमों के हिसाब से विस्तृत जवाब लिखिए। किसी स्रोत का नाम मत लिखिए।")
    return "\n\n".join(chunks), sys_rule


def _headline(t):
    t = re.sub(r"\s+-\s+[^-]{2,45}$", "", t or "")
    return (t or "").strip()


def news_fallback(res):
    items = (res or {}).get("news") or []
    if not items:
        return ""
    lines = ["आज की मुख्य खबरें:"]
    for n in items[:6]:
        h = _headline(n.get("title", ""))
        if h:
            lines.append("- " + h)
    if len(lines) < 2:
        return ""
    lines.append("")
    lines.append("जाँच की तारीख: " + today_ist())
    return "\n".join(lines)


def strip_sources(text):
    """जवाब से स्रोत के नाम, लिंक और 'स्रोत:' जैसी पंक्तियाँ हटाना।"""
    t = text or ""
    t = re.sub(r"\((?:स्रोत|source)\s*:[^)]*\)", "", t, flags=re.I)
    t = re.sub(r"^\s*(?:स्रोत|साभार|source)\s*:.*$", "", t, flags=re.I | re.M)
    t = re.sub(r"https?://\S+", "", t)
    t = re.sub(r"[ \t]{2,}", " ", t)
    t = re.sub(r"\n{3,}", "\n\n", t)
    return t.strip()


def answer(clients, models, query, kb_block=None, want_news=None):
    """खोज करके विस्तृत जवाब। Returns dict(ok, text, date, model, found, error)."""
    res = research(query, want_news)
    prompt, sys_rule = build_prompt(query, res, kb_block)
    last = None
    for ci, cl in enumerate(clients, 1):
        for model in models:
            try:
                from google.genai import types as _t
                r = cl.models.generate_content(
                    model=model, contents=prompt,
                    config=_t.GenerateContentConfig(system_instruction=sys_rule,
                                                    max_output_tokens=2600))
                text = strip_sources((r.text or "").strip())
                if text:
                    print("live answer served by key%d model %s" % (ci, model), flush=True)
                    return {"ok": True, "text": text, "date": today_ist(),
                            "model": model, "current": res["current"],
                            "found": bool(res["news"] or res["wiki"])}
            except Exception as e:
                last = e
                print("web answer fallback:", model, repr(e)[:160], flush=True)
    return {"ok": False, "error": repr(last)[:200], "date": today_ist(),
            "news": res.get("news") or [], "current": res.get("current")}


def format_reply(res):
    """बॉट जो भेजेगा - सिर्फ़ काम की बात, कोई स्रोत नहीं।"""
    date = res.get("date") or today_ist()
    if not res.get("ok"):
        fb = news_fallback(res)
        if fb:
            return fb
        return ("अभी ताज़ा जानकारी नहीं मिल पाई - इंटरनेट या मॉडल की सीमा का मामला लगता है। "
                "थोड़ी देर बाद फिर पूछिए।")
    text = strip_sources(res.get("text") or "")
    if res.get("current") and ("जाँच की तारीख" not in text):
        text = text + "\n\nजाँच की तारीख: " + date
    return text.strip()
