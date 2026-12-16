# गणित मोड - हर सवाल कदम दर कदम, सरल हिंदी में।
# दृष्टिबाधित छात्र स्क्रीन रीडर से सुनता है, इसलिए:
#   - हर कदम एक अलग पंक्ति में
#   - संख्याएँ अंकों में, पर गुणा, भाग, बराबर, प्रतिशत शब्दों में
#   - कोई तालिका, चित्र, सूत्र का खाली ढाँचा नहीं
#   - जहाँ मुमकिन हो, हिसाब यहीं सटीक निकाला जाता है (कोई अनुमान नहीं)
import math
import re
from fractions import Fraction

DEV = str.maketrans("०१२३४५६७८९", "0123456789")

OP_WORD = {"+": "जोड़", "-": "घटा", "*": "गुणा", "/": "बटा"}

MAX_STEPS = 14


def _n(t):
    """देवनागरी अंक हटाकर साधारण अंक।"""
    t = (t or "").translate(DEV)
    t = t.replace("×", " * ").replace("✕", " * ").replace("÷", " / ")
    t = t.replace("−", "-").replace("–", "-")
    return t


def _dec(v):
    s = ("%.4f" % float(v)).rstrip("0").rstrip(".")
    if s == "-0":
        s = "0"
    return s.replace(".", " दशमलव ")


def num(x):
    """संख्या ऐसे लिखिए कि स्क्रीन रीडर ठीक पढ़े।"""
    if isinstance(x, Fraction):
        if x.denominator == 1:
            return str(x.numerator)
        k = x.denominator
        while k % 2 == 0:
            k //= 2
        while k % 5 == 0:
            k //= 5
        v = float(x)
        two_dp = abs(round(v, 2) - v) < 1e-9
        if k == 1 and two_dp and abs(v) >= 1:
            return _dec(v)
        return "%d बटा %d" % (x.numerator, x.denominator)
    if isinstance(x, float):
        if abs(x - round(x)) < 1e-9:
            return str(int(round(x)))
        return _dec(x)
    return str(x)


def _frac(x):
    """float/str -> Fraction जहाँ साफ़ हो।"""
    if isinstance(x, Fraction):
        return x
    return Fraction(str(x)).limit_denominator(1000000)


def money(x):
    """रुपये, दो दशमलव तक।"""
    v = float(x)
    if abs(v - round(v)) < 1e-9:
        return "%s रुपये" % str(int(round(v)))
    return "%s रुपये" % ("%.2f" % v).replace(".", " दशमलव ")


def _nums(t):
    return [float(x) for x in re.findall(r"\d+(?:\.\d+)?", t)]


def snum(x):
    """ऋण संख्या भी स्क्रीन रीडर ठीक पढ़े।"""
    v = float(x)
    if v < 0:
        return "ऋण " + num(-v)
    return num(v)


def _after(t, kws, window=22):
    """कीवर्ड के बाद आने वाली पहली संख्या।"""
    for kw in kws:
        for m in re.finditer(kw, t):
            seg = t[m.end():m.end() + window]
            mm = re.search(r"\d+(?:\.\d+)?", seg)
            if mm:
                return float(mm.group())
    return None


def _before_num(t, kws, window=24):
    """कीवर्ड से ठीक पहले आने वाली संख्या।"""
    for kw in kws:
        for m in re.finditer(kw, t):
            seg = t[max(0, m.start() - window):m.start()]
            nums = re.findall(r"\d+(?:\.\d+)?", seg)
            if nums:
                return float(nums[-1])
    return None


def _unit(t, square=False):
    for u in ("सेमी", "सेंटीमीटर", "मीटर", "किलोमीटर", "किमी", "इंच", "फुट"):
        if u in t:
            return ("वर्ग " + u) if square else u
    return "वर्ग इकाई" if square else "इकाई"

def _has(t, *kws):
    return any(k in t for k in kws)


def _line(step, text):
    return "कदम %d. %s" % (step, text)


def _pack(topic, steps, final, extra=None):
    out = []
    steps = [s.strip() for s in steps if s and s.strip()]
    number = len(steps) >= 3
    n = 1
    for s in steps:
        if s.startswith("तरीका") or s.startswith("अंतिम उत्तर"):
            out.append(s)
        elif number:
            out.append("कदम %d. %s" % (n, s))
            n += 1
        else:
            out.append(s)
    for s in (extra or []):
        out.append(s)
    out.append("अंतिम उत्तर. " + final)
    out = out[:MAX_STEPS + 3]
    return {"topic": topic, "steps": out, "final": final,
            "text": "\n".join(out), "source": "engine"}


# ---------------------------------------------------------------- भाग और गुणा

def _calc(a, op, b):
    a = _frac(a)
    b = _frac(b)
    if op == "+":
        return a + b
    if op == "-":
        return a - b
    if op == "*":
        return a * b
    if b == 0:
        return None
    return a / b


def _calc_line(a, op, b, r):
    return "%s %s %s बराबर %s" % (num(a), OP_WORD[op], num(b), num(r))


TWO_NUM_PATTERNS = [
    (r"(\d+(?:\.\d+)?)\s*को\s*(\d+(?:\.\d+)?)\s*से\s*(?:भाग|बाँट|बांट)", "/"),
    (r"(\d+(?:\.\d+)?)\s*को\s*(\d+(?:\.\d+)?)\s*से\s*गुणा", "*"),
    (r"(\d+(?:\.\d+)?)\s*(?:और|तथा)\s*(\d+(?:\.\d+)?)\s*(?:को\s*)?जोड़", "+"),
    (r"(\d+(?:\.\d+)?)\s*(?:में\s*से|से)\s*(\d+(?:\.\d+)?)\s*(?:को\s*)?घटा", "-"),
    (r"(\d+(?:\.\d+)?)\s*का\s*(\d+(?:\.\d+)?)\s*गुणा", "*"),
    (r"(\d+(?:\.\d+)?)\s*(?:को|का)\s*(\d+(?:\.\d+)?)\s*जोड़", "+"),
    (r"(\d+(?:\.\d+)?)\s*गुणा\s*(\d+(?:\.\d+)?)", "*"),
    (r"(\d+(?:\.\d+)?)\s*भाग\s*(\d+(?:\.\d+)?)", "/"),
    (r"(\d+(?:\.\d+)?)\s*(?:जोड़|जमा)\s*(\d+(?:\.\d+)?)", "+"),
    (r"(\d+(?:\.\d+)?)\s*घटा\s*(\d+(?:\.\d+)?)", "-"),
]


def _solve_simple(q):
    """सीधा जोड़, घटाव, गुणा, भाग - जैसे 284 को 4 से भाग दो।"""
    t = _n(q)
    for pat, op in TWO_NUM_PATTERNS:
        m = re.search(pat, t)
        if not m:
            continue
        a, b = m.group(1), m.group(2)
        r = _calc(a, op, b)
        if r is None:
            return _pack("भाग", ["शून्य से भाग नहीं होता। सवाल फिर से लिखिए।"],
                         "उत्तर नहीं निकला")
        steps = [
            "सवाल है %s %s %s।" % (num(float(a)), OP_WORD[op], num(float(b))),
            _calc_line(float(a), op, b, r) + "।",
        ]
        return _pack("साधारण हिसाब", steps,
                     "%s %s %s बराबर %s" % (num(float(a)), OP_WORD[op], num(float(b)), num(r)))
    # सिर्फ़ अंक और चिह्न
    body = t.strip().rstrip("=?").strip()
    if re.fullmatch(r"[\d\s+\-*/().]+", body or "") and re.search(r"\d", body) and re.search(r"[+\-*/]", body):
        val, steps = _eval_expr(body)
        if val is not None:
            return _pack("साधारण हिसाब", steps, num(val))
    return None


def _eval_expr(body):
    """BODMAS, हर चरण दिखाकर।"""
    toks = re.findall(r"\d+(?:\.\d+)?|[+\-*/()]", body.replace(" ", ""))
    if not toks:
        return None, []
    steps = []
    items = []
    i = 0
    while i < len(toks):
        tk = toks[i]
        if re.fullmatch(r"\d+(?:\.\d+)?", tk):
            items.append(_frac(float(tk)))
            i += 1
        elif tk in "+-*/":
            items.append(tk)
            i += 1
        elif tk == "(":
            depth = 1
            j = i + 1
            while j < len(toks) and depth:
                if toks[j] == "(":
                    depth += 1
                elif toks[j] == ")":
                    depth -= 1
                j += 1
            inner = toks[i + 1:j - 1]
            v, st = _eval_expr("".join(inner))
            if v is None:
                return None, []
            steps.extend(st)
            items.append(_frac(v))
            i = j
        else:
            return None, []
    if not items:
        return None, []
    if not any(isinstance(x, str) for x in items):
        return items[0], steps
    # पहले गुणा और भाग
    k = 0
    while k < len(items):
        if isinstance(items[k], str) and items[k] in "*/":
            if k == 0 or k + 1 >= len(items):
                return None, []
            a, op, b = items[k - 1], items[k], items[k + 1]
            if not isinstance(a, Fraction) or not isinstance(b, Fraction):
                return None, []
            r = _calc(a, op, b)
            if r is None:
                return None, []
            steps.append(_calc_line(a, op, b, r) + "।")
            items[k - 1:k + 2] = [r]
            k = max(0, k - 1)
        else:
            k += 1
    # फिर बाएँ से दाएँ जोड़ और घटाव
    while len(items) > 1:
        a, op, b = items[0], items[1], items[2]
        if not isinstance(a, Fraction) or not isinstance(b, Fraction) or op not in "+-":
            return None, []
        r = _calc(a, op, b)
        if r is None:
            return None, []
        steps.append(_calc_line(a, op, b, r) + "।")
        items[0:3] = [r]
    if not isinstance(items[0], Fraction):
        return None, []
    return items[0], steps


# ---------------------------------------------------------------- प्रतिशत

def _pct(q):
    t = _n(q)
    if "प्रतिशत" not in t and "%" not in t:
        return None
    t2 = t.replace("%", " प्रतिशत ")
    ns = _nums(t2)
    if not ns:
        return None

    # कितना प्रतिशत है
    m = re.search(r"(\d+(?:\.\d+)?)\s*(?:,|)\s*(\d+(?:\.\d+)?)\s*का\s*कितना\s*प्रतिशत", t2)
    if m:
        part, whole = float(m.group(1)), float(m.group(2))
        if whole == 0:
            return None
        r = _frac(part) * 100 / _frac(whole)
        steps = [
            "सवाल है, %s, %s का कितना प्रतिशत है।" % (num(part), num(whole)),
            "तरीका यह है कि पहले भाग को दूसरे से भाग देते हैं, फिर सौ से गुणा करते हैं।",
            _calc_line(part, "/", whole, _frac(part) / _frac(whole)) + "।",
            _calc_line(_frac(part) / _frac(whole), "*", 100, r) + "।",
        ]
        return _pack("प्रतिशत", steps, "%s, %s का %s प्रतिशत है" % (num(part), num(whole), num(r)))

    # वृद्धि या कमी
    m = re.search(r"(\d+(?:\.\d+)?)\s*(?:में|से)\s*(\d+(?:\.\d+)?)\s*प्रतिशत\s*(?:की\s*)?(वृद्धि|बढ़ोतरी|बढ़ा|कमी|घटाव|घटा)", t2)
    if m:
        base, rate, kind = float(m.group(1)), float(m.group(2)), m.group(3)
        up = kind in ("वृद्धि", "बढ़ोतरी", "बढ़ा")
        part = _frac(base) * _frac(rate) / 100
        r = _frac(base) + part if up else _frac(base) - part
        steps = [
            "सवाल है, %s में %s प्रतिशत की %s कितनी होगी।" % (num(base), num(rate), "वृद्धि" if up else "कमी"),
            "पहले %s प्रतिशत का हिस्सा निकालते हैं।" % num(rate),
            _calc_line(base, "*", rate, _frac(base) * _frac(rate)) + "।",
            _calc_line(_frac(base) * _frac(rate), "/", 100, part) + "।",
            "अब %s %s %s करते हैं।" % (num(base), "जोड़" if up else "घटा", num(part)),
            _calc_line(base, "+" if up else "-", part, r) + "।",
        ]
        return _pack("प्रतिशत", steps, "%s में %s प्रतिशत की %s के बाद %s" % (
            num(base), num(rate), "वृद्धि" if up else "कमी", num(r)))

    # छूट
    m = re.search(r"(\d+(?:\.\d+)?)\s*(?:रुपये|रुपए|का)?\s*पर\s*(\d+(?:\.\d+)?)\s*प्रतिशत\s*(?:की\s*)?छूट", t2)
    if m:
        base, rate = float(m.group(1)), float(m.group(2))
        cut = _frac(base) * _frac(rate) / 100
        r = _frac(base) - cut
        steps = [
            "सवाल है, %s रुपये पर %s प्रतिशत छूट है, तो कितने रुपये देने होंगे।" % (num(base), num(rate)),
            "पहले छूट की रकम निकालते हैं, यानी %s का %s प्रतिशत।" % (num(base), num(rate)),
            _calc_line(base, "*", rate, _frac(base) * _frac(rate)) + "।",
            _calc_line(_frac(base) * _frac(rate), "/", 100, cut) + "।",
            "अब छूट को असली कीमत में से घटाते हैं।",
            _calc_line(base, "-", cut, r) + "।",
        ]
        return _pack("प्रतिशत", steps,
                     "%s रुपये पर %s प्रतिशत छूट के बाद %s देने होंगे" % (
                         num(base), num(rate), money(r)))

    # अंकों का प्रतिशत
    m = re.search(r"(\d+(?:\.\d+)?)\s*में\s*से\s*(\d+(?:\.\d+)?)\s*(?:अंक|नंबर|संख्या)?[^0-9]{0,20}?कितन[ेीा]\s*प्रतिशत", t2)
    if m:
        whole, part = float(m.group(1)), float(m.group(2))
        if whole:
            r = _frac(part) * 100 / _frac(whole)
            steps = ["सवाल है, %s में से %s मिले, तो कितने प्रतिशत हुए।" % (num(whole), num(part)),
                     "तरीका है, मिले हुए अंकों को कुल अंकों से भाग देकर 100 से गुणा करना।",
                     _calc_line(part, "/", whole, _frac(part) / _frac(whole)) + "।",
                     _calc_line(_frac(part) / _frac(whole), "*", 100, r) + "।"]
            return _pack("प्रतिशत", steps,
                         "%s में से %s, यानी %s प्रतिशत" % (num(whole), num(part), num(r)))

    # X का Y प्रतिशत
    m = re.search(r"(\d+(?:\.\d+)?)\s*का\s*(\d+(?:\.\d+)?)\s*प्रतिशत", t2)
    if m:
        whole, rate = float(m.group(1)), float(m.group(2))
        part = _frac(whole) * _frac(rate) / 100
        steps = [
            "सवाल है, %s का %s प्रतिशत कितना है।" % (num(whole), num(rate)),
            "%s प्रतिशत का मतलब है %s बटा 100।" % (num(rate), num(rate)),
            "इसलिए पहले %s को %s से गुणा करते हैं।" % (num(whole), num(rate)),
            _calc_line(whole, "*", rate, _frac(whole) * _frac(rate)) + "।",
            "अब उसे 100 से भाग देते हैं।",
            _calc_line(_frac(whole) * _frac(rate), "/", 100, part) + "।",
        ]
        return _pack("प्रतिशत", steps,
                     "%s का %s प्रतिशत बराबर %s" % (num(whole), num(rate), num(part)),
                     extra=["तरीका. पहले गुणा कीजिए, फिर 100 से भाग दीजिए।"])
    return None


# ---------------------------------------------------------------- औसत

def _avg(q):
    t = _n(q)
    if "औसत" not in t:
        return None
    ns = _nums(t)
    # N संख्याओं का औसत A है, योग कितना
    m = re.search(r"(\d+)\s*(?:संख्या|संख्याओं|numbers?)", t)
    if m and "योग" in t and len(ns) >= 2:
        cnt, avg = float(ns[0]), float(ns[1])
        r = _frac(cnt) * _frac(avg)
        steps = [
            "सवाल है, %s संख्याओं का औसत %s है, तो उनका योग कितना होगा।" % (num(cnt), num(avg)),
            "औसत का मतलब है योग बटा संख्या की गिनती।",
            "इसलिए योग निकालने के लिए औसत को गिनती से गुणा करते हैं।",
            _calc_line(avg, "*", cnt, r) + "।",
        ]
        return _pack("औसत", steps, "योग बराबर %s" % num(r))
    if len(ns) >= 2:
        total = sum(_frac(x) for x in ns)
        cnt = len(ns)
        r = total / cnt
        steps = [
            "दी हुई संख्याएँ हैं %s।" % ", ".join(num(x) for x in ns),
            "पहले सबको जोड़ते हैं।",
            "जोड़ बराबर %s।" % num(total),
            "अब गिनते हैं कि कितनी संख्याएँ हैं। कुल %s संख्याएँ हैं।" % num(cnt),
            _calc_line(total, "/", cnt, r) + "।",
        ]
        return _pack("औसत", steps,
                     "औसत बराबर %s" % num(r),
                     extra=["तरीका. सबको जोड़िए, फिर संख्याओं की गिनती से भाग दीजिए।"])
    return None


# ---------------------------------------------------------------- लाभ हानि

def _profit(q):
    t = _n(q)
    if not _has(t, "लाभ", "हानि", "घाटा", "क्रय", "विक्रय", "बेचा", "बेची", "बेच", "खरीद"):
        return None
    cp = _after(t, ["क्रय मूल्य", "क्रयमूल्य", "लागत मूल्य", "लागत", "खरीद मूल्य", "खरीद दाम"])
    if cp is None:
        cp = _before_num(t, ["में खरीद", "खरीदकर", "खरीदा", "खरीदी", "में लिया"])
    sp = _after(t, ["विक्रय मूल्य", "विक्रयमूल्य", "बिक्री मूल्य", "बिक्री"])
    if sp is None:
        sp = _before_num(t, ["में बेचा", "में बेची", "में बेच", "बेच दिया", "बेचा", "बेची"])
    if cp is None or sp is None or cp <= 0:
        return None
    cp_f, sp_f = _frac(cp), _frac(sp)
    diff = sp_f - cp_f
    profit = diff >= 0
    pct = abs(diff) * 100 / cp_f
    steps = [
        "क्रय मूल्य है %s और विक्रय मूल्य है %s।" % (money(cp), money(sp)),
        "पहले देखते हैं कि विक्रय मूल्य क्रय मूल्य से ज़्यादा है या कम।",
        ("विक्रय मूल्य ज़्यादा है, इसलिए लाभ हुआ है।" if profit
         else "विक्रय मूल्य कम है, इसलिए हानि हुई है।"),
        "लाभ या हानि निकालने के लिए बड़ी रकम में से छोटी रकम घटाते हैं।",
        _calc_line(sp_f, "-", cp_f, diff) + "।",
        "अब प्रतिशत निकालने के लिए इस अंतर को क्रय मूल्य से भाग देकर 100 से गुणा करते हैं।",
        _calc_line(abs(diff), "/", cp_f, abs(diff) / cp_f) + "।",
        _calc_line(abs(diff) / cp_f, "*", 100, pct) + "।",
    ]
    return _pack("लाभ हानि", steps,
                 "%s %s, यानी %s प्रतिशत" % ("लाभ" if profit else "हानि",
                                              money(abs(diff)), num(pct)),
                 extra=["तरीका. लाभ या हानि बटा क्रय मूल्य, फिर 100 से गुणा।"])


# ---------------------------------------------------------------- ब्याज

def _interest_parts(t):
    """ब्याज के तीन हिस्से - मूलधन, दर, समय - आम बोलचाल के ढंग से भी सही।
    दर वह संख्या है जिसके आगे % या प्रतिशत/फ़ीसदी हो; समय वह जिसके आगे साल/महीने/दिन हो।
    एक ही संख्या दो बार काम में नहीं आती, इसलिए "2 साल" को दर मत समझो।"""
    used = []

    def free(a, b):
        return all(b <= x or a >= y for x, y in used)

    r = None
    y = None
    ytxt = None
    p = None
    for m in re.finditer(r"(\d+(?:\.\d+)?)\s*(?:%|प्रतिशत|फ़ीसदी|फीसदी|percent)", t):
        if free(m.start(1), m.end(1)):
            r = float(m.group(1))
            used.append((m.start(1), m.end(1)))
            break
    for m in re.finditer(r"(\d+(?:\.\d+)?)\s*(साल|वर्ष|महीने|माह|महीना|दिन)", t):
        if free(m.start(1), m.end(1)):
            n = float(m.group(1))
            u = m.group(2)
            used.append((m.start(1), m.end(1)))
            if "दिन" in u:
                y = n / 365.0
                ytxt = "%s दिन" % num(n)
            elif "मही" in u:
                y = n / 12.0
                ytxt = "%s महीने" % num(n)
            else:
                y = n
                ytxt = "%s साल" % num(n)
            break
    for kw in ("मूलधन", "मूल राशि", "मूलराशि", "धनराशि"):
        for mm in re.finditer(kw, t):
            seg = t[mm.end():mm.end() + 24]
            for nm in re.finditer(r"\d+(?:\.\d+)?", seg):
                a = mm.end() + nm.start()
                b = mm.end() + nm.end()
                if free(a, b):
                    p = float(nm.group())
                    used.append((a, b))
                    break
            if p is not None:
                break
        if p is not None:
            break
    if p is None:
        for kw in ("रुपये", "रुपए", "रुपयों", "₹"):
            for mm in re.finditer(kw, t):
                st = max(0, mm.start() - 24)
                seg = t[st:mm.start()]
                nums = list(re.finditer(r"\d+(?:\.\d+)?", seg))
                if not nums:
                    continue
                nm = nums[-1]
                a = st + nm.start()
                b = st + nm.end()
                if free(a, b):
                    p = float(nm.group())
                    used.append((a, b))
                    break
            if p is not None:
                break
    if r is None:
        for mm in re.finditer("दर", t):
            seg = t[mm.end():mm.end() + 18]
            for nm in re.finditer(r"\d+(?:\.\d+)?", seg):
                a = mm.end() + nm.start()
                b = mm.end() + nm.end()
                if free(a, b):
                    r = float(nm.group())
                    used.append((a, b))
                    break
            if r is not None:
                break
    if p is None:
        for nm in re.finditer(r"\d+(?:\.\d+)?", t):
            if free(nm.start(), nm.end()):
                p = float(nm.group())
                used.append((nm.start(), nm.end()))
                break
    return p, r, y, ytxt


def _interest(q):
    t = _n(q)
    if not _has(t, "ब्याज", "ब्याज़", "interest"):
        return None
    ci = _has(t, "चक्रवृद्धि", "compound")
    p, r, years, ytxt = _interest_parts(t)
    if p is None or r is None or years is None:
        return None
    p_f, r_f, y_f = _frac(p), _frac(r), _frac(years)
    if ci:
        if y_f.denominator != 1:
            return None
        amount = p_f * (1 + r_f / 100) ** int(y_f)
        interest = amount - p_f
        steps = ["मूलधन %s, दर %s प्रतिशत सालाना, समय %s।" % (money(p), num(r), ytxt),
                 "चक्रवृद्धि ब्याज में हर साल का ब्याज मूलधन में जुड़ जाता है, इसलिए हर साल रकम बढ़ती जाती है।"]
        cur = p_f
        for yr in range(1, int(y_f) + 1):
            add = cur * r_f / 100
            prev = cur
            cur = cur + add
            steps.append("%s साल बाद, %s पर %s प्रतिशत ब्याज %s, मिलाकर %s।" % (
                num(yr), money(prev), num(r), money(add), money(cur)))
        steps.append("अब मिश्रधन में से मूलधन घटाते हैं।")
        steps.append(_calc_line(amount, "-", p_f, interest) + "।")
        return _pack("चक्रवृद्धि ब्याज", steps,
                     "चक्रवृद्धि ब्याज बराबर %s, और कुल मिश्रधन %s" % (money(interest), money(amount)))
    si = p_f * r_f * y_f / 100
    steps = [
        "मूलधन %s, दर %s प्रतिशत सालाना, समय %s।" % (money(p), num(r), ytxt),
        "साधारण ब्याज का तरीका है, मूलधन गुणा दर गुणा समय, फिर 100 से भाग।",
        _calc_line(p, "*", r, p_f * r_f) + "।",
        _calc_line(p_f * r_f, "*", num(years), p_f * r_f * y_f) + "।",
        _calc_line(p_f * r_f * y_f, "/", 100, si) + "।",
        "कुल रकम निकालने के लिए ब्याज को मूलधन में जोड़ते हैं।",
        _calc_line(si, "+", p_f, si + p_f) + "।",
    ]
    return _pack("साधारण ब्याज", steps,
                 "साधारण ब्याज बराबर %s, और कुल रकम %s" % (money(si), money(si + p_f)),
                 extra=["तरीका. मूलधन गुणा दर गुणा समय, फिर 100 से भाग।"])


# ---------------------------------------------------------------- गति दूरी समय

def _tsd(q):
    t = _n(q)
    if not _has(t, "गति", "चाल", "दूरी", "प्रति घंटा", "प्रतिघंटा", "किमी प्रति"):
        return None
    speed = None
    m = re.search(r"(\d+(?:\.\d+)?)\s*(?:किमी|किलोमीटर|km)\s*(?:प्रति|/|पर)\s*(?:घंटा|घंटे|hour)", t)
    if m:
        speed = float(m.group(1))
        t = t[:m.start()] + " " + t[m.end():]
    else:
        m = re.search(r"(\d+(?:\.\d+)?)\s*(?:मीटर|m)\s*(?:प्रति|/)\s*(?:सेकंड|s)(?![\u0900-\u097F])", t)
        if m:
            speed = float(m.group(1)) * 18 / 5
            t = t[:m.start()] + " " + t[m.end():]
    dist = None
    m = re.search(r"(\d+(?:\.\d+)?)\s*(?:किमी|किलोमीटर|km)(?![\u0900-\u097F])", t)
    if m:
        dist = float(m.group(1))
        t = t[:m.start()] + " " + t[m.end():]
    else:
        m = re.search(r"(\d+(?:\.\d+)?)\s*(?:मीटर|m)(?![\u0900-\u097F])", t)
        if m:
            dist = float(m.group(1)) / 1000
            t = t[:m.start()] + " " + t[m.end():]
    tim = None
    m = re.search(r"(\d+(?:\.\d+)?)\s*(?:घंटा|घंटे|hour)", t)
    if m:
        tim = float(m.group(1))
    else:
        m = re.search(r"(\d+(?:\.\d+)?)\s*(?:मिनट|minute)", t)
        if m:
            tim = float(m.group(1)) / 60
        else:
            m = re.search(r"(\d+(?:\.\d+)?)\s*(?:सेकंड|second)", t)
            if m:
                tim = float(m.group(1)) / 3600
    known = [x for x in (speed, dist, tim) if x is not None]
    if len(known) < 2:
        return None
    if speed is None:
        r = _frac(dist) / _frac(round(tim, 6))
        steps = ["दूरी %s किलोमीटर है और समय %s घंटे है।" % (num(dist), num(round(tim, 4))),
                 "चाल निकालने का तरीका है, दूरी बटा समय।",
                 _calc_line(dist, "/", num(round(tim, 4)), r) + "।"]
        return _pack("गति दूरी समय", steps, "चाल बराबर %s किलोमीटर प्रति घंटा" % num(r))
    if dist is None:
        r = _frac(speed) * _frac(round(tim, 6))
        steps = ["चाल %s किलोमीटर प्रति घंटा है और समय %s घंटे है।" % (num(speed), num(round(tim, 4))),
                 "दूरी निकालने का तरीका है, चाल गुणा समय।",
                 _calc_line(speed, "*", num(round(tim, 4)), r) + "।"]
        return _pack("गति दूरी समय", steps, "दूरी बराबर %s किलोमीटर" % num(r))
    r = _frac(dist) / _frac(speed)
    mins = float(r) * 60
    steps = ["चाल %s किलोमीटर प्रति घंटा है और दूरी %s किलोमीटर है।" % (num(speed), num(dist)),
             "समय निकालने का तरीका है, दूरी बटा चाल।",
             _calc_line(dist, "/", speed, r) + "।"]
    if abs(float(r) - round(float(r))) < 1e-9:
        return _pack("गति दूरी समय", steps, "समय बराबर %s घंटे" % num(int(round(float(r)))))
    return _pack("गति दूरी समय", steps, "समय बराबर %s घंटे, यानी %s मिनट" % (
        num(r), num(round(mins, 2))))


# ---------------------------------------------------------------- समय और काम

def _work(q):
    t = _n(q)
    if not _has(t, "काम", "काम करता", "काम करती", "काम खत्म", "दिन में पूरा"):
        return None
    days = [float(x) for x in re.findall(r"(\d+(?:\.\d+)?)\s*(?:दिन|घंटे|घंटा|hour|day)", t)]
    if len(days) < 2:
        return None
    days = days[:3]
    rates = [_frac(1) / _frac(d) for d in days]
    total_rate = sum(rates)
    r = 1 / total_rate
    steps = []
    for i, (d, rt) in enumerate(zip(days, rates), 1):
        steps.append("जो %s दिन में काम पूरा करता है, उसका एक दिन का हिस्सा %s है।" % (num(d), num(rt)))
    steps.append("दोनों के एक दिन के हिस्से जोड़ते हैं, जोड़ बराबर %s।" % num(total_rate))
    steps.append("पूरा काम 1 माना है, इसलिए 1 को एक दिन के हिस्से से भाग देते हैं।")
    steps.append("भाग देने पर %s दिन आते हैं।" % num(r))
    return _pack("समय और काम", steps,
                 "दोनों मिलकर काम %s दिन में पूरा करेंगे" % num(r),
                 extra=["तरीका. हर आदमी का एक दिन का हिस्सा निकालिए, जोड़िए, फिर एक को उस जोड़ से भाग दीजिए।"])


# ---------------------------------------------------------------- ल.स. म.स.

def _lc_hcf(q):
    t = _n(q)
    low = t.lower()
    want_lcm = _has(t, "ल.स", "लस", "लघुत्तम", "lcm")
    want_hcf = _has(t, "म.स", "मस", "महत्तम", "hcf", "gcd")
    if not (want_lcm or want_hcf):
        return None
    ns = [int(x) for x in re.findall(r"\d+", t) if int(x) > 1]
    if len(ns) < 2:
        return None
    ns = ns[:3]
    g = 0
    for x in ns:
        g = math.gcd(g, x)
    l = 1
    for x in ns:
        l = l * x // math.gcd(l, x)
    def _pf(x):
        parts = []
        d = 2
        y = x
        while d * d <= y:
            if y % d == 0:
                c = 0
                while y % d == 0:
                    y //= d
                    c += 1
                parts.append("%d का %d बार" % (d, c) if c > 1 else str(d))
            d += 1
        if y > 1:
            parts.append(str(y))
        return parts
    steps = ["संख्याएँ हैं %s।" % ", ".join(str(x) for x in ns)]
    for x in ns:
        steps.append("%d के अभाज्य गुणनखंड हैं %s।" % (x, ", ".join(_pf(x))))
    if want_hcf:
        steps.append("महत्तम समापवर्तक वह बड़ी संख्या है जो सबको पूरा-पूरा बाँट दे।")
        steps.append("सबमें जो गुणनखंड सामान्य हैं, उनका गुणनफल लेते हैं।")
        return _pack("म.स. और ल.स.", steps, "%s का म.स. बराबर %d" % (
            " और ".join(str(x) for x in ns), g))
    steps.append("लघुत्तम समापवर्त्य वह छोटी संख्या है जो सबसे पूरी-पूरी बँट जाए।")
    steps.append("हर अभाज्य गुणनखंड की सबसे बड़ी बार लेकर गुणा करते हैं।")
    return _pack("म.स. और ल.स.", steps, "%s का ल.स. बराबर %d" % (
        " और ".join(str(x) for x in ns), l))


# ---------------------------------------------------------------- संख्या पद्धति

def _number(q):
    t = _n(q)
    if _has(t, "वर्गमूल", "वर्ग मूल", "वर्गमूल"):
        m = re.search(r"(\d+(?:\.\d+)?)\s*का\s*वर्ग\s*मूल", t) or re.search(r"वर्गमूल\s*(\d+(?:\.\d+)?)", t)
        if m:
            x = float(m.group(1))
            root = math.sqrt(x)
            steps = ["सवाल है, %s का वर्गमूल।" % num(x),
                     "वर्गमूल वह संख्या है जिसे अपने से गुणा करने पर %s आए।" % num(x)]
            if abs(root - round(root)) < 1e-9:
                r = int(round(root))
                steps.append("जाँच कीजिए, %s गुणा %s बराबर %s।" % (num(r), num(r), num(r * r)))
                return _pack("वर्गमूल", steps, "%s का वर्गमूल बराबर %s" % (num(x), num(r)))
            steps.append("यह पूरा वर्ग नहीं है, इसलिए दशमलव में उत्तर आएगा।")
            return _pack("वर्गमूल", steps, "%s का वर्गमूल लगभग %s" % (num(x), num(round(root, 3))))
    if _has(t, "अभाज्य", "prime"):
        m = re.search(r"(\d+)", t)
        if m:
            x = int(m.group(1))
            if x < 2:
                return _pack("अभाज्य संख्या", ["%d अभाज्य नहीं है।" % x], "%d अभाज्य नहीं है" % x)
            d = 2
            found = None
            while d * d <= x:
                if x % d == 0:
                    found = d
                    break
                d += 1
            steps = ["सवाल है, क्या %d अभाज्य संख्या है।" % x,
                     "अभाज्य वह संख्या है जो सिर्फ़ एक और अपने से बँटे।",
                     "इसलिए 2 से शुरू करके जाँचते हैं कि कोई संख्या इसे पूरा बाँटती है या नहीं।"]
            if found:
                steps.append("%d को %d पूरा बाँट देता है।" % (x, found))
                return _pack("अभाज्य संख्या", steps, "%d अभाज्य नहीं है, यह %d का गुणज है" % (x, found))
            steps.append("इसे 2 से लेकर %d तक कोई संख्या पूरा नहीं बाँटती।" % (d - 1))
            return _pack("अभाज्य संख्या", steps, "%d अभाज्य संख्या है" % x)
    m = re.search(r"(\d+(?:\.\d+)?)\s*का\s*(वर्ग|घन)", t)
    if m:
        x = float(m.group(1))
        if m.group(2) == "वर्ग":
            r = _frac(x) * _frac(x)
            steps = ["सवाल है, %s का वर्ग।" % num(x),
                     "वर्ग का मतलब है संख्या को अपने से गुणा करना।",
                     _calc_line(x, "*", x, r) + "।"]
            return _pack("वर्ग", steps, "%s का वर्ग बराबर %s" % (num(x), num(r)))
        r = _frac(x) * _frac(x) * _frac(x)
        steps = ["सवाल है, %s का घन।" % num(x),
                 "घन का मतलब है संख्या को तीन बार अपने से गुणा करना।",
                 _calc_line(x, "*", x, _frac(x) * _frac(x)) + "।",
                 _calc_line(_frac(x) * _frac(x), "*", x, r) + "।"]
        return _pack("घन", steps, "%s का घन बराबर %s" % (num(x), num(r)))
    return None


# ---------------------------------------------------------------- क्षेत्रमिति

def _pi_for(r):
    """22 बटा 7 जब संख्या 7 की गुणज हो, वरना 3 दशमलव 14।"""
    try:
        if abs(float(r) * 2 - round(float(r) * 2)) < 1e-9 and (float(r) * 2) % 7 == 0:
            return Fraction(22, 7), "22 बटा 7"
    except Exception:
        pass
    return Fraction(314, 100), "3 दशमलव 14"


def _geom(q):
    t = _n(q)
    if not _has(t, "क्षेत्रफल", "परिमाप", "आयतन", "परिधि", "वृत्त", "आयत", "वर्ग", "त्रिभुज",
                "घन", "बेलन", "गोला"):
        return None
    lvl = _after(t, ["लंबाई", "लम्बाई", "भुजा", "त्रिज्या", "आधार"])
    wid = _after(t, ["चौड़ाई", "चौडाई"])
    hei = _after(t, ["ऊँचाई", "ऊंचाई", "उंचाई"])
    u1 = _unit(t)
    u2 = _unit(t, True)
    if _has(t, "त्रिभुज"):
        b = lvl if lvl is not None else _after(t, ["आधार"])
        h = hei
        if b is None or h is None:
            return None
        area = _frac(b) * _frac(h) / 2
        steps = ["त्रिभुज का आधार %s और ऊँचाई %s है।" % (num(b), num(h)),
                 "त्रिभुज का क्षेत्रफल का तरीका है, आधार गुणा ऊँचाई बटा 2।",
                 _calc_line(b, "*", h, _frac(b) * _frac(h)) + "।",
                 _calc_line(_frac(b) * _frac(h), "/", 2, area) + "।"]
        return _pack("क्षेत्रमिति", steps, "त्रिभुज का क्षेत्रफल बराबर %s %s" % (num(area), u2))
    if _has(t, "घनाभ"):
        if lvl is None or wid is None or hei is None:
            return None
        vol = _frac(lvl) * _frac(wid) * _frac(hei)
        steps = ["घनाभ की लंबाई %s, चौड़ाई %s और ऊँचाई %s है।" % (num(lvl), num(wid), num(hei)),
                 "आयतन का तरीका है, लंबाई गुणा चौड़ाई गुणा ऊँचाई।",
                 _calc_line(lvl, "*", wid, _frac(lvl) * _frac(wid)) + "।",
                 _calc_line(_frac(lvl) * _frac(wid), "*", hei, vol) + "।"]
        return _pack("क्षेत्रमिति", steps, "घनाभ का आयतन बराबर %s घन %s" % (num(vol), u1))
    if _has(t, "बेलन"):
        r = lvl
        if r is None or hei is None:
            return None
        pi, piw = _pi_for(r)
        rr = _frac(r) * _frac(r)
        vol = pi * rr * _frac(hei)
        steps = ["बेलन की त्रिज्या %s और ऊँचाई %s है।" % (num(r), num(hei)),
                 "बेलन का आयतन निकालने का तरीका है, पाई गुणा त्रिज्या गुणा त्रिज्या गुणा ऊँचाई। यहाँ पाई को %s लेते हैं।" % piw,
                 _calc_line(r, "*", r, rr) + "।",
                 _calc_line(rr, "*", hei, rr * _frac(hei)) + "।",
                 "%s गुणा %s बराबर %s।" % (num(rr * _frac(hei)), piw, num(vol))]
        return _pack("क्षेत्रमिति", steps, "बेलन का आयतन बराबर %s घन %s" % (num(vol), u1))
    if _has(t, "वृत्त", "परिधि", "गोला"):
        r = _after(t, ["त्रिज्या", "अर्धव्यास"])
        if r is None:
            return None
        pi, piw = _pi_for(r)
        rr = _frac(r) * _frac(r)
        if _has(t, "परिधि", "परिमाप") and not _has(t, "क्षेत्रफल"):
            c = 2 * pi * _frac(r)
            steps = ["वृत्त की त्रिज्या %s है।" % num(r),
                     "परिधि का तरीका है, 2 गुणा पाई गुणा त्रिज्या। यहाँ पाई को %s लेते हैं।" % piw,
                     "2 गुणा %s बराबर %s।" % (num(r), num(2 * _frac(r))),
                     "%s गुणा %s बराबर %s।" % (num(2 * _frac(r)), piw, num(c))]
            return _pack("क्षेत्रमिति", steps, "वृत्त की परिधि बराबर %s %s" % (num(c), u1))
        area = pi * rr
        steps = ["वृत्त की त्रिज्या %s है।" % num(r),
                 "क्षेत्रफल का तरीका है, पाई गुणा त्रिज्या गुणा त्रिज्या। यहाँ पाई को %s लेते हैं।" % piw,
                 _calc_line(r, "*", r, rr) + "।",
                 "%s गुणा %s बराबर %s।" % (num(rr), piw, num(area))]
        return _pack("क्षेत्रमिति", steps, "वृत्त का क्षेत्रफल बराबर %s %s" % (num(area), u2))
    if _has(t, "वर्ग") and not _has(t, "वर्गमूल", "वर्ग मूल"):
        a = lvl
        if a is None:
            return None
        if _has(t, "परिमाप", "परिधि"):
            p = 4 * _frac(a)
            steps = ["वर्ग की भुजा %s है।" % num(a),
                     "वर्ग की चारों भुजाएँ बराबर होती हैं।",
                     "परिमाप का तरीका है, 4 गुणा भुजा।",
                     _calc_line(4, "*", a, p) + "।"]
            return _pack("क्षेत्रमिति", steps, "वर्ग का परिमाप बराबर %s %s" % (num(p), u1))
        if _has(t, "आयतन"):
            v = _frac(a) ** 3
            steps = ["घन की भुजा %s है।" % num(a),
                     "घन का आयतन निकालने के लिए भुजा को तीन बार अपने से गुणा करते हैं।",
                     _calc_line(a, "*", a, _frac(a) * _frac(a)) + "।",
                     _calc_line(_frac(a) * _frac(a), "*", a, v) + "।"]
            return _pack("क्षेत्रमिति", steps, "घन का आयतन बराबर %s घन %s" % (num(v), u1))
        area = _frac(a) * _frac(a)
        steps = ["वर्ग की भुजा %s है।" % num(a),
                 "वर्ग का क्षेत्रफल का तरीका है, भुजा गुणा भुजा।",
                 _calc_line(a, "*", a, area) + "।"]
        return _pack("क्षेत्रमिति", steps, "वर्ग का क्षेत्रफल बराबर %s %s" % (num(area), u2))
    if _has(t, "आयत"):
        if lvl is None or wid is None:
            return None
        area = _frac(lvl) * _frac(wid)
        peri = 2 * (_frac(lvl) + _frac(wid))
        steps = ["आयत की लंबाई %s और चौड़ाई %s है।" % (num(lvl), num(wid)),
                 "क्षेत्रफल का तरीका है, लंबाई गुणा चौड़ाई।",
                 _calc_line(lvl, "*", wid, area) + "।",
                 "परिमाप का तरीका है, लंबाई जोड़ चौड़ाई, फिर 2 से गुणा।",
                 "%s जोड़ %s बराबर %s।" % (num(lvl), num(wid), num(_frac(lvl) + _frac(wid))),
                 _calc_line(2, "*", num(_frac(lvl) + _frac(wid)), peri) + "।"]
        return _pack("क्षेत्रमिति", steps,
                     "आयत का क्षेत्रफल %s %s और परिमाप %s %s" % (num(area), u2, num(peri), u1))
    return None


# ---------------------------------------------------------------- बीजगणित

def _terms(side):
    s = side.replace(" ", "").replace("²", "^2").replace("स्क्वायर", "^2").replace("वर्ग", "^2")
    s = s.replace("−", "-").replace("=", "").replace("*", "")
    s = re.sub(r"^\+", "", s)
    return [p for p in re.split(r"(?=[+-])", s) if p]


def _coeffs(side):
    a = b = c = 0
    for p in _terms(side):
        if "x^2" in p or "X^2" in p:
            co = p.replace("x^2", "").replace("X^2", "")
            if co in ("", "+"):
                a += 1
            elif co == "-":
                a -= 1
            else:
                try:
                    a += float(co)
                except ValueError:
                    return None
        elif "x" in p or "X" in p:
            co = p.replace("x", "").replace("X", "")
            if co in ("", "+"):
                b += 1
            elif co == "-":
                b -= 1
            else:
                try:
                    b += float(co)
                except ValueError:
                    return None
        else:
            try:
                c += float(p)
            except ValueError:
                return None
    return a, b, c


def _algebra(q):
    t = _n(q)
    t = t.replace("बराबर", "=").replace("का वर्ग", "^2").replace("का स्क्वायर", "^2")
    if "=" not in t:
        return None
    if not re.search(r"[xX]", t):
        return None
    t = t.replace("स्क्वायर", "^2").replace("वर्ग", "^2")
    t = t.replace("घटा", "-").replace("जोड़", "+").replace("जमा", "+").replace("गुणा", "*")
    left, right = t.split("=", 1)
    m = re.match(r"\s*([0-9xX^+\-*. ]+)", right)
    if not m:
        return None
    right = m.group(1)
    lc = _coeffs(left)
    rc = _coeffs(right)
    if lc is None or rc is None:
        return None
    a = lc[0] - rc[0]
    b = lc[1] - rc[1]
    c = lc[2] - rc[2]
    if a == 0 and b == 0:
        return None
    if a == 0:
        sol = _frac(-c) / _frac(b)
        simple = (rc[0] == 0 and rc[1] == 0)
        steps = []
        if simple:
            steps.append("समीकरण में x का गुणांक %s है और अलग संख्या %s है।" % (num(b), snum(lc[2])))
            steps.append("पहले अलग संख्या %s को दूसरी तरफ़ ले जाते हैं, चिह्न उलट जाता है।" % snum(lc[2]))
        else:
            steps.append("दोनों तरफ़ के x वाले भाग और संख्याएँ अलग-अलग करते हैं।")
        steps.append("अब %s गुणा x बराबर %s बचता है।" % (num(b), snum(-c)))
        steps.append("दोनों तरफ़ %s से भाग देते हैं।" % num(b))
        steps.append("%s बटा %s बराबर %s।" % (snum(-c), num(b), num(sol)))
        steps.append("जाँच के लिए x की जगह %s रखिए, समीकरण सही बैठता है।" % num(sol))
        return _pack("बीजगणित", steps, "x बराबर %s" % num(sol))
    D = b * b - 4 * a * c
    steps = [
        "समीकरण को इस रूप में लिखते हैं, a गुणा x का वर्ग, जोड़ b गुणा x, जोड़ c, बराबर 0।",
        "यहाँ a बराबर %s, b बराबर %s, c बराबर %s।" % (num(a), snum(b), snum(c)),
        "पहले विवेचक निकालते हैं, जो b का वर्ग घटा 4 गुणा a गुणा c होता है।",
        "%s का वर्ग बराबर %s।" % (snum(b), num(b * b)),
        "4 गुणा %s गुणा %s बराबर %s।" % (num(a), snum(c), num(4 * a * c)),
        "विवेचक बराबर %s घटा %s, यानी %s।" % (num(b * b), num(4 * a * c), num(D)),
    ]
    if D < 0:
        steps.append("विवेचक ऋणात्मक है, इसलिए इस समीकरण का कोई वास्तविक मूल नहीं है।")
        return _pack("बीजगणित", steps, "कोई वास्तविक मूल नहीं है")
    root = math.sqrt(D)
    r1 = (-b + root) / (2 * a)
    r2 = (-b - root) / (2 * a)
    steps.append("मूल का सूत्र है, ऋण b जोड़ या घटा विवेचक का वर्गमूल, बटा 2 गुणा a।")
    if abs(root - round(root)) < 1e-9:
        steps.append("विवेचक का वर्गमूल %s है।" % num(int(round(root))))
        steps.append("पहला मूल, %s जोड़ %s, बटा %s, यानी %s।" % (
            snum(-b), num(int(round(root))), num(2 * a), num(round(r1, 4))))
        steps.append("दूसरा मूल, %s घटा %s, बटा %s, यानी %s।" % (
            snum(-b), num(int(round(root))), num(2 * a), num(round(r2, 4))))
    else:
        steps.append("विवेचक का वर्गमूल पूरा नहीं आता, इसलिए उत्तर दशमलव में आएगा।")
        steps.append("पहला मूल बराबर %s।" % num(round(r1, 4)))
        steps.append("दूसरा मूल बराबर %s।" % num(round(r2, 4)))
    return _pack("बीजगणित", steps,
                 "x बराबर %s या x बराबर %s" % (num(round(r1, 4)), num(round(r2, 4))))


# ---------------------------------------------------------------- अनुपात

def _ratio(q):
    t = _n(q)
    if not _has(t, "अनुपात", "ratio"):
        return None
    m = re.search(r"(\d+(?:\.\d+)?)\s*(?:बटा|:|इस\s*अनुपात)\s*(\d+(?:\.\d+)?)", t)
    if not m:
        return None
    a, b = float(m.group(1)), float(m.group(2))
    total = _after(t, ["योग", "कुल", "जोड़", "राशि", "मिलाकर"])
    if total is None:
        return None
    parts = _frac(a) + _frac(b)
    unit = _frac(total) / parts
    p1 = unit * _frac(a)
    p2 = unit * _frac(b)
    steps = ["अनुपात %s बटा %s है और कुल %s है।" % (num(a), num(b), num(total)),
             "अनुपात के दोनों भागों को जोड़ते हैं, %s जोड़ %s बराबर %s।" % (num(a), num(b), num(parts)),
             "इसका मतलब कुल %s हिस्से हैं।" % num(parts),
             "एक हिस्से का मान निकालने के लिए कुल को हिस्सों से भाग देते हैं।",
             _calc_line(total, "/", num(parts), unit) + "।",
             "पहला भाग, %s गुणा %s बराबर %s।" % (num(a), num(unit), num(p1)),
             "दूसरा भाग, %s गुणा %s बराबर %s।" % (num(b), num(unit), num(p2))]
    return _pack("अनुपात", steps, "पहली संख्या %s और दूसरी संख्या %s" % (num(p1), num(p2)))


# ---------------------------------------------------------------- मुख्य ढाँचा

SOLVERS = [
    ("बीजगणित", _algebra),
    ("क्षेत्रमिति", _geom),
    ("म.स. और ल.स.", _lc_hcf),
    ("लाभ हानि", _profit),
    ("ब्याज", _interest),
    ("समय और काम", _work),
    ("गति दूरी समय", _tsd),
    ("अनुपात", _ratio),
    ("औसत", _avg),
    ("प्रतिशत", _pct),
    ("संख्या पद्धति", _number),
    ("साधारण हिसाब", _solve_simple),
]

STRONG_WORDS = ("प्रतिशत", "ब्याज", "औसत", "अनुपात", "क्षेत्रफल", "परिमाप", "परिधि", "आयतन",
                "ल.स", "म.स", "समीकरण", "वर्गमूल", "लाभ", "हानि", "चक्रवृद्धि", "साधारण ब्याज",
                "प्रति घंटा", "काम करता", "काम करती", "अभाज्य", "घन", "वर्ग", "बराबर", "हल करो",
                "किमी", "मीटर", "सेमी", "त्रिज्या", "भुजा", "लंबाई", "चौड़ाई", "ऊँचाई",
                "बेच", "खरीद", "छूट", "गुणा", "भाग", "जोड़", "घटा", "दिन में")


def engine(q, strong_only=False):
    """सवाल को यहीं हल करने की कोशिश। जवाब मिले तो dict, वरना None।"""
    q = (q or "").strip()
    if not q or len(q) > 400:
        return None
    if strong_only:
        t = _n(q)
        if not any(w in t for w in STRONG_WORDS):
            return None
        if not re.search(r"\d", t):
            return None
    for _name, fn in SOLVERS:
        try:
            r = fn(q)
        except Exception:
            r = None
        if r:
            r["steps"] = r["steps"][:MAX_STEPS + 2]
            r["text"] = "\n".join(r["steps"])
            return r
    return None


def _clean_ai(text):
    """जवाब की पंक्तियाँ, बिना तारे, डॉलर और फ़ालतू चिह्न।"""
    t = (text or "").strip()
    t = re.sub(r"\$([^$]*)\$", r"\1", t)
    t = re.sub(r"[*#`_|<>{}~^\\]", "", t)
    t = re.sub(r"[ \t]+", " ", t)
    return [ln.strip() for ln in t.splitlines() if ln.strip()]


def _tidy_ai(lines):
    """सिर्फ़ कदम रखिए, और अंतिम उत्तर सबसे आखिर में।"""
    start = 0
    for i, ln in enumerate(lines):
        if ln.startswith("कदम") or re.match(r"^(step|चरण)\s*1", ln, re.I):
            start = i
            break
    lines = lines[start:]
    final = None
    keep = []
    for ln in lines:
        low = ln.lower()
        if ln.startswith("अंतिम उत्तर") or ln.startswith("उत्तर.") or low.startswith("final answer"):
            final = ln
        else:
            keep.append(ln)
    keep = keep[:16]
    if not final:
        last = keep[-1] if keep else ""
        last = re.sub(r"^(कदम\s*\d+\s*[.।:]?\s*)", "", last)
        final = "अंतिम उत्तर. " + last
    return keep + [final]


def answer(q, ask=None, system=None, check_system=None, check_sys=None):
    """पहले अपना सटीक हिसाब, फिर ज़रूरत पड़े तो शिक्षक वाला जवाब।"""
    r = engine(q)
    if r:
        return r
    if not ask:
        return None
    try:
        raw = ask(q, system=system)
    except Exception:
        raw = ""
    lines = _clean_ai(raw)
    if not lines:
        return None
    if check_system and len("\n".join(lines)) > 60:
        try:
            fixed = ask(check_system % "\n".join(lines), system=check_sys or system)
            flines = _clean_ai(fixed)
            if len("\n".join(flines)) > 40:
                lines = flines
        except Exception:
            pass
    lines = _tidy_ai(lines)
    text = "\n".join(lines)
    return {"topic": "सवाल", "steps": lines, "final": lines[-1],
            "text": text, "source": "ai"}


TOPICS_HELP = """गणित मोड में ये सब चलता है:

प्रतिशत, औसत, अनुपात, लाभ और हानि, साधारण ब्याज, चक्रवृद्धि ब्याज, गति दूरी समय, समय और काम, ल.स. और म.स., वर्गमूल और वर्ग, अभाज्य संख्या, क्षेत्रफल, परिमाप, आयतन, रेखीय और द्विघात समीकरण, और सीधा जोड़ घटाव गुणा भाग।

ऐसे पूछिए:
/maths 500 का 20 प्रतिशत कितना है
/maths 12 और 18 का ल.स. बताओ
/maths 2x जोड़ 5 बराबर 17, x का मान निकालो
/maths एक दुकानदार ने 500 रुपये में खरीदकर 600 रुपये में बेचा, लाभ प्रतिशत कितना
/maths 1000 रुपये पर 10 प्रतिशत सालाना से 2 साल का साधारण ब्याज
/maths 60 किमी प्रति घंटा की चाल से 180 किमी जाने में कितना समय लगेगा
/maths एक आदमी 10 दिन में और दूसरा 15 दिन में काम करता है, साथ में कितने दिन
/maths त्रिज्या 7 सेमी वाले वृत्त का क्षेत्रफल

जवाब हर कदम अलग पंक्ति में आएगा, और आवाज़ में भी सुनाया जाएगा। पिछला जवाब फिर सुनने के लिए /voice लिखिए।"""
