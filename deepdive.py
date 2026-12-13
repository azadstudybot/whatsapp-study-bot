"""डीप डाइव - किसी भी विषय की लंबी, पूरी और सरल हिंदी में व्याख्या।

आज़ाद के नियम (memory: study-books, study-audio):
  - कुछ भी छूटना नहीं चाहिए, हर टॉपिक गहराई से।
  - सरल भाषा, छोटे वाक्य।
  - तालिका, चित्र, तारे, हैश नहीं - दृष्टिबाधित छात्र स्क्रीन रीडर से सुनता है।
  - जहाँ उसकी किताबें या नोट्स में सामग्री है, वहीं से लिया जाए और स्रोत बताया जाए।

यह मॉड्यूल एक बार में पूरा लंबा जवाब नहीं माँगता - पहले भागों की सूची बनाता है,
फिर हर भाग अलग से लिखवाता है। इससे free plan की छोटी सीमा में भी लंबा जवाब बनता है
और बीच में कोई भाग छूटता नहीं।
"""

import json
import re

MAX_SECTIONS = 12

PLAN_SYSTEM = ("आप एक अनुभवी शिक्षक हैं जो पूरी तरह दृष्टिबाधित छात्र के लिए पढ़ाई की सामग्री "
               "बनाते हैं। छात्र स्क्रीन रीडर से सुनता है और आवाज़ में भी सुनता है।")

PLAN_PROMPT = """विषय: %s
स्तर: %s

इस विषय को बिल्कुल शुरुआत से लेकर गहराई तक पूरा समझाने के लिए भागों की सूची बनाइए।

नियम:
1. 10 से %d भाग रखिए। हर भाग एक बड़ा उपविषय है। भाग कम मत रखिए - विषय को पूरा खोलने के लिए इतने भाग चाहिए।
2. विषय का कोई ज़रूरी हिस्सा न छूटे - अर्थ, परिभाषा, कारण, प्रकार, प्रक्रिया, उदाहरण, महत्व, और जहाँ लागू हो वहाँ भारत या परीक्षा से जुड़ी बात।
3. क्रम सीखने लायक हो - पहले आसान बुनियाद, फिर गहरी बात।
3ख. सारे भाग इसी विषय के अंदर रहें - जुड़े हुए दूसरे विषयों पर मत जाइए।
4. हर भाग का नाम छोटा और साफ़ हो, जैसे "संविधान का अर्थ और ज़रूरत"।
5. सिर्फ़ JSON दीजिए, कुछ और नहीं:
{"sections":["पहला भाग","दूसरा भाग"]}
""" % ("%s", "%s", MAX_SECTIONS)

SECTION_SYSTEM = """आप एक शिक्षक हैं और पूरी तरह दृष्टिबाधित छात्र के लिए पढ़ाई की सामग्री लिख रहे हैं।
छात्र स्क्रीन रीडर से पढ़ता है और आवाज़ में सुनता है।

नियम:
1. सरल, आसान हिंदी। छोटे वाक्य। रोज़मर्रा के शब्द। कठिन शब्द पहली बार आए तो कोष्ठक में आसान अर्थ।
2. कुछ भी छोटा मत कीजिए। हर ज़रूरी बात पूरी लिखिए। "आदि", "वगैरह", "इत्यादि" लिखकर बात अधूरी मत छोड़िए - जो बात है वह लिखिए।
3. एक पैराग्राफ में एक ही बात। पैराग्राफ छोटे रखिए।
4. तालिका, चित्र, तारे, हैश, नंबरिंग का भारी ढाँचा नहीं। सिर्फ़ सीधे वाक्य और पैराग्राफ।
5. दिखने वाली बात कभी न लिखिए - "नीचे देखिए", "ऊपर दिया है", "चित्र में", "तालिका में" जैसे शब्द नहीं।
6. किताब, नोट्स, पेज, इकाई या स्रोत का ज़िक्र कभी मत कीजिए - "स्रोत" वाली कोई पंक्ति नहीं। सिर्फ़ सीधी शिक्षक जैसी बात लिखिए।
7. हर भाग कम से कम 450 शब्द का हो, ज़रूरत हो तो 600 शब्द तक। जल्दी में मत लिखिए - पूरा विषय खोलिए।
8. आखिर में "दोहराइए -" लिखकर दो-तीन छोटे वाक्यों में इस भाग की सबसे ज़रूरी बातें दोहराइए।
"""

SECTION_PROMPT = """विषय: %s
स्तर: %s
पूरे विषय के भाग: %s

अब सिर्फ़ यह भाग लिखना है - भाग %d: %s

इस भाग को पूरा खोलिए - कम से कम 450 शब्द। हर पहलू, हर कारण, हर उदाहरण।

पहली पंक्ति में भाग का शीर्षक लिखिए। उसके बाद पैराग्राफ़।
इस भाग के विषय पर ही रहिए। दूसरे भागों की बात मत दोहराइए, और विषय से हटकर दूसरे विषय पर मत जाइए।
इस भाग के अंदर की हर बात पूरी लिखिए, कुछ भी छोटा मत कीजिए।"""

KB_NOTE = """आज़ाद की अपनी किताबों और नोट्स से मिले अंश नीचे हैं।

इन्हें सिर्फ़ पढ़कर समझने के लिए दिया गया है - तथ्य इनसे लीजिए, पर लिखे हुए में किताब, नोट्स, पेज, इकाई या स्रोत का ज़िक्र बिल्कुल मत कीजिए।
"स्रोत -", "किताब में लिखा है", "आपके नोट्स के अनुसार", "इकाई 3 में" - ऐसी कोई पंक्ति या वाक्य नहीं।
सिर्फ़ सीधी शिक्षक जैसी बात लिखिए, जैसे कोई शिक्षक कक्षा में समझा रहा हो।
अगर कोई अंश इस भाग के विषय से नहीं जुड़ता, तो उसे छोड़ दीजिए।

अंश:
%s"""

def level_hint(topic):
    """विषय में लिखे स्तर को पहचानिए।"""
    t = (topic or "").lower()
    if re.search(r"कक्षा\s*\d|class\s*\d|स्कूल|school|10वीं|12वीं|दसवीं|बारहवीं", t):
        return "स्कूल का छात्र (कक्षा 9 से 12) - बिल्कुल आसान भाषा, कठिन शब्द कम"
    if re.search(r"\bba\b|\bbsc\b|\bma\b|कॉलेज|college|डिग्री|degree|स्नातक|यूनिवर्सिटी|university|परीक्षा|semester|सेमेस्टर", t):
        return "स्नातक (डिग्री) का छात्र - परिभाषाएँ, कारण, विद्वानों के विचार और उदाहरण भी, पर भाषा सरल"
    return "बिल्कुल शुरुआत से लेकर गहराई तक - पहले आसान बुनियाद, फिर विस्तार; स्कूल और डिग्री, दोनों स्तर की बात शामिल"


def clean(t):
    """स्क्रीन रीडर के लिए साफ़ कीजिए: तारे, हैश, कोष्ठक के संकेत हटाइए।"""
    t = t or ""
    t = re.sub(r"```[a-zA-Z]*", " ", t)
    t = re.sub(r"^[ \t]*[-*•][ \t]+", "", t, flags=re.M)
    t = re.sub(r"[*#`|<>{}~^\\]", " ", t)
    t = re.sub(r"[ \t]+", " ", t)
    t = t.replace("—", ",").replace("–", ",")
    lines = [ln.strip() for ln in t.splitlines()]
    lines = [ln for ln in lines if not re.match(r"^\s*(स्रोत|स्रोत\s*:|Source)\b", ln)]
    out = []
    for ln in lines:
        if not ln:
            if out and out[-1] != "":
                out.append("")
            continue
        out.append(ln)
    return "\n".join(out).strip()


def _clean_title(s):
    t = (s or "").strip()
    t = t.strip("`\"'“”‘’ ")
    t = re.sub(r"[,;:]+$", "", t).strip()
    t = re.sub(r"^(भाग|अध्याय|part)\s*[0-9०-९]+\s*[:.\-–]?\s*", "", t, flags=re.I)
    t = re.sub(r"^[0-9०-९]+\s*[.):\-–]\s*", "", t)
    t = re.sub(r"^[\-–•*]+", "", t).strip()
    return t.strip("`\"'“”‘’ ,;:.")


def _looks_like_title(t):
    if len(t) < 4 or len(t) > 120:
        return False
    low = t.lower()
    if any(x in low for x in ("```", "json", "sections", "{", "}", "[", "]")):
        return False
    if not re.search(r"[\u0900-\u097F]", t):
        return False
    return True


def parse_plan(raw, limit=MAX_SECTIONS):
    """JSON से भागों की सूची निकालिए; JSON टूटा हो तो पंक्तियों से।"""
    txt = (raw or "").replace("```json", "").replace("```", "")
    items = []
    for candidate in (txt, (re.search(r"\{.*\}", txt, re.S) or [None])[0],
                      (re.search(r"\[.*\]", txt, re.S) or [None])[0]):
        if not candidate:
            continue
        try:
            data = json.loads(candidate)
        except Exception:
            continue
        if isinstance(data, dict):
            data = data.get("sections") or data.get("parts") or []
        if isinstance(data, list):
            items = [str(x) for x in data if str(x).strip()]
        if items:
            break
    if not items:
        for ln in txt.splitlines():
            ln = ln.strip().strip(",")
            if ln:
                items.append(ln)
    seen = []
    for it in items:
        t = _clean_title(it)
        if _looks_like_title(t) and t not in seen:
            seen.append(t)
    return seen[:limit]


def plan(topic, ask, kb_block="", level=""):
    """पहला कदम: विषय को भागों में बाँटिए।"""
    prompt = PLAN_PROMPT % (topic, level or level_hint(topic))
    if kb_block:
        prompt = ("आज़ाद की किताबों और नोट्स में इस विषय से जुड़ी जो सामग्री मिली है वह नीचे है। "
                  "भागों की सूची बनाते समय इसका इस्तेमाल सिर्फ़ इसी विषय की बात के लिए कीजिए। "
                  "अंश में दूसरे विषयों की बात हो तो उसे छोड़ दीजिए - इस विषय से हटकर कोई भाग मत बनाइए।\n\n"
                  + kb_block[:4500] + "\n\n" + prompt)
    raw = ask(prompt, system=PLAN_SYSTEM)
    secs = parse_plan(raw)
    if len(secs) < 3:
        raise RuntimeError("plan too short: %r" % (raw or "")[:200])
    return secs


def section(topic, title, index, total, titles, ask, kb_block="", level=""):
    """एक भाग पूरा लिखवाइए।"""
    prompt = SECTION_PROMPT % (topic, level or level_hint(topic),
                               " | ".join(titles), index, title)
    if kb_block:
        prompt = prompt + "\n\n" + KB_NOTE % kb_block[:5000] + "\n\nअब भाग %d (%s) लिखिए।" % (index, title)
    raw = ask(prompt, system=SECTION_SYSTEM)
    body = clean(raw)
    if not body:
        raise RuntimeError("empty section %s" % title)
    # शीर्षक पहले से मौजूद हो तो दोहराइए मत
    lines = body.splitlines()
    first = lines[0].strip() if lines else ""
    fclean = _clean_title(first)
    if first and (fclean == _clean_title(title) or _clean_title(title) in fclean
                  or (len(fclean) > 4 and fclean in _clean_title(title))):
        body = "\n".join(lines[1:]).strip()
    return body


def voice_chunks(text, limit=1500):
    """लंबे पाठ को आवाज़ के हिस्सों में बाँटिए - पैराग्राफ के बीच से।"""
    paras = [p.strip() for p in re.split(r"\n\s*\n", text or "") if p.strip()]
    if not paras:
        paras = [p.strip() for p in (text or "").splitlines() if p.strip()]
    chunks = []
    cur = ""
    for p in paras:
        if len(p) > limit:
            # बहुत लंबा पैराग्राफ - वाक्यों पर तोड़िए
            sents = re.split(r"(?<=[।!?])\s+", p)
            for s in sents:
                if len(cur) + len(s) + 1 > limit and cur:
                    chunks.append(cur.strip())
                    cur = ""
                cur += (s + " ")
            continue
        if len(cur) + len(p) + 2 > limit and cur:
            chunks.append(cur.strip())
            cur = ""
        cur += p + "\n\n"
    if cur.strip():
        chunks.append(cur.strip())
    return chunks


def word_count(text):
    return len(re.findall(r"[\u0900-\u097F]+|[A-Za-z]+", text or ""))
