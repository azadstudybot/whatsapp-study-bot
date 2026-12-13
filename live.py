"""ताज़ा जानकारी - Google Search grounding से आज का जवाब।

Live answers for questions whose answer changes daily (vacancies, notices,
results, current affairs). The model searches the web itself; this module only
builds the rules, reads the sources out of the response, and refuses to pass off
a stale answer as a current one.
"""

import datetime
import re

from google.genai import types

LIVE_SYSTEM = """
आप आज़ाद के सहायक हैं। वह पूर्ण दृष्टिबाधित हैं और स्क्रीन रीडर से पढ़ते हैं, इसलिए सरल हिंदी में छोटे वाक्यों में लिखिए; तालिका, तारे, हैश और इमोजी न लगाइए।

नियम, इन्हें हर जवाब में पालन करें:
1. सिर्फ़ वही बात लिखिए जो आज की वेब खोज में मिली हो। याद से कोई तारीख, वैकेंसी, संख्या या नाम न लिखिए।
2. हर ज़रूरी बात के साथ स्रोत का नाम लिखिए, जैसे (स्रोत: दैनिक जागरण) या (स्रोत: dsssb.delhi.gov.in)।
3. नौकरी, भर्ती, आवेदन की अंतिम तिथि, परीक्षा तिथि, रिज़ल्ट और योजना की तारीख के मामले में सिर्फ़ आधिकारिक या भरोसेमंद स्रोत से लिखिए, और तारीख पूरी लिखिए।
4. अगर खोज में भरोसेमंद जवाब न मिले तो साफ़ लिखिए: "आज की जाँच में इसका पक्का जवाब नहीं मिला।" कुछ भी अंदाज़े से न लिखिए।
5. जवाब के अंत में एक पंक्ति में लिखिए कि आपने कब देखा, जैसे: जाँच की तारीख: 13-12-2026।
"""

# सवाल जिनका जवाब रोज़ बदलता है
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

_WORD_RE = re.compile(r"[\u0900-\u097F]+|[a-z]+")


def is_current_question(text):
    """क्या यह सवाल आज की ताज़ा जानकारी माँगता है?"""
    if not text:
        return False
    low = text.lower()
    for w in CURRENT_WORDS:
        if w in low:
            return True
    return False


def today_ist():
    now = datetime.datetime.utcnow() + datetime.timedelta(hours=5, minutes=30)
    return now.strftime("%d-%m-%Y")


def answer(client, models, query, timeout_note=None):
    """खोज के साथ जवाब। Returns dict(ok, text, sources, date, model, error)."""
    cfg = types.GenerateContentConfig(
        tools=[types.Tool(google_search=types.GoogleSearch())],
        system_instruction=LIVE_SYSTEM,
    )
    last = None
    for model in models:
        try:
            r = client.models.generate_content(model=model, contents=query, config=cfg)
        except Exception as e:
            last = e
            print("live search fallback:", model, repr(e)[:160], flush=True)
            continue
        text = (r.text or "").strip()
        sources = []
        try:
            md = r.candidates[0].grounding_metadata if r.candidates else None
        except Exception:
            md = None
        if md is not None:
            for c in (getattr(md, "grounding_chunks", None) or []):
                w = getattr(c, "web", None)
                if w is None:
                    continue
                title = (getattr(w, "title", "") or "").strip()
                uri = (getattr(w, "uri", "") or "").strip()
                if title or uri:
                    pair = (title or uri, uri)
                    if pair not in sources:
                        sources.append(pair)
        return {"ok": True, "text": text, "sources": sources, "date": today_ist(), "model": model}
    return {"ok": False, "error": repr(last)[:200], "date": today_ist()}


def format_reply(res):
    """बॉट जो भेजेगा।"""
    if not res.get("ok"):
        return ("अभी ताज़ा खोज नहीं हो पाई - खोज सेवा की सीमा पूरी हो गई है या इंटरनेट नहीं मिला। "
                "थोड़ी देर बाद /live लिखकर फिर पूछिए।")
    text = (res.get("text") or "").strip()
    date = res.get("date") or today_ist()
    if not res.get("sources"):
        head = "आज की खोज में इसका पक्का जवाब नहीं मिला।"
        if text:
            head += "\n\n" + text
        return head + "\n\nजाँच की तारीख: " + date
    lines = [text, "", "स्रोत:"]
    for title, uri in res["sources"][:6]:
        lines.append("- " + (title or uri))
    lines.append("जाँच की तारीख: " + date)
    return "\n".join(lines)
