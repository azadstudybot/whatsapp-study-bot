import base64
import contextvars
import datetime
import hmac
import io
import json
import os
import re
import subprocess
import tempfile
import threading
import time
import uuid
import wave
from collections import OrderedDict

import requests
from flask import Flask, request, jsonify, send_file, abort, Response
from google import genai
from google.genai import types
from docx import Document
from docx.oxml.ns import qn
from docx.shared import Pt

import maths

try:
    import kb as study_kb
except Exception as _kb_err:  # index missing: bot still works, just without his books
    study_kb = None
    print("kb import failed", repr(_kb_err)[:200], flush=True)

try:
    import live
except Exception as _live_err:
    live = None
    print("live import failed", repr(_live_err)[:200], flush=True)

try:
    import syllabus as upsc
except Exception as _syl_err:
    upsc = None
    print("syllabus import failed", repr(_syl_err)[:200], flush=True)

try:
    import deepdive
except Exception as _dd_err:
    deepdive = None
    print("deepdive import failed", repr(_dd_err)[:200], flush=True)

try:
    import dil
except Exception as _dil_err:
    dil = None
    print("dil import failed", repr(_dil_err)[:200], flush=True)

app = Flask(__name__)
app.config["MAX_CONTENT_LENGTH"] = 19 * 1024 * 1024

MODEL = os.environ.get("GEMINI_MODEL", "gemini-3.5-flash")
MODEL_CANDIDATES = [MODEL, "gemini-3.5-flash", "gemini-2.5-flash"]
# हल्का मॉडल: रोज़ 500 अनुरोध प्रति प्रोजेक्ट (भारी 3.x Flash पर सिर्फ़ 20)
MODEL_LITE = os.environ.get("GEMINI_MODEL_LITE", "gemini-3.5-flash-lite")
LITE_ORDER = [MODEL_LITE, "gemini-3.5-flash-lite", "gemini-flash-lite-latest", "gemini-3.1-flash-lite"]
LIVE_MODELS = list(LITE_ORDER)
_model_ok = {"name": MODEL}
_HTTP_OPTS = types.HttpOptions(retry_options=types.HttpRetryOptions(attempts=1))
client = genai.Client(api_key=os.environ["GEMINI_API_KEY"], http_options=_HTTP_OPTS)
_EXTRA_KEYS = []
for _n in ("2", "3"):
    _v = (os.environ.get("GEMINI_API_KEY_" + _n) or "").strip()
    if not _v:
        continue
    try:
        _EXTRA_KEYS.append((genai.Client(api_key=_v, http_options=_HTTP_OPTS), "key" + _n))
    except Exception as _ke:
        print("extra key client failed", _n, repr(_ke)[:150], flush=True)


def _clients():
    return [(client, "key1")] + list(_EXTRA_KEYS)
# Secret path segment: only people with the link can open the web page.
LINK_KEY = os.environ.get("STUDY_LINK_KEY", "")

# Parked WhatsApp path (optional, needs Meta setup).
WHATSAPP_TOKEN = os.environ.get("WHATSAPP_TOKEN", "")
PHONE_NUMBER_ID = os.environ.get("PHONE_NUMBER_ID", "")
VERIFY_TOKEN = os.environ.get("VERIFY_TOKEN", "")
GRAPH = "https://graph.facebook.com/v21.0"

SYSTEM_INSTRUCTION = """
आप एक सहायक AI बॉट हैं। हमेशा सरल हिंदी में उत्तर दें। उपयोगकर्ता पूर्ण दृष्टिबाधित है और स्क्रीन रीडर से पढ़ता है, इसलिए तालिका, इमोजी, तारे (*), हैश (#) और भारी चिह्न न लगाएँ; छोटे वाक्य और सीधी संख्या वाली सूची रखें।
आपके मुख्य काम:
1. किताब और नोट्स बनाना
2. पुराने पेपर हल करना (कदम-दर-कदम)
3. विषय समझाना
4. सवालों के जवाब देना
5. संदेश और ईमेल का मसौदा लिखना
6. जब उपयोगकर्ता Word फ़ाइल माँगे, तो जवाब की पहली पंक्ति में सिर्फ़ [DOCX: शीर्षक] लिखें, और उसके नीचे पूरा पाठ दें।
अगर कोई आवाज़ की फ़ाइल या फ़ोटो या PDF मिले तो उसकी सामग्री के आधार पर जवाब दें।
"""

KB_NOTE = """
नीचे आज़ाद की अपनी किताबों और नोट्स से मिले अंश दिए गए हैं। इन अंशों में जो जानकारी सवाल से जुड़ती है उसी से पूरा और विस्तृत जवाब बनाइए, आसान हिंदी में।
किसी किताब, इकाई, पेज, वेबसाइट, स्रोत या लिंक का नाम जवाब में मत लिखिए, और यह भी मत कहिए कि यह जानकारी कहाँ से ली जा सकती है। सिर्फ़ काम की बात लिखिए।
कुछ अंश अंग्रेज़ी में हो सकते हैं - उनका जवाब भी हिंदी में ही दें, और ज़रूरी अंग्रेज़ी शब्द के साथ उसका हिंदी अर्थ भी लिखें।
जवाब दो-तीन पैराग्राफ या ज़रूरत हो तो उससे ज़्यादा हो, हर वाक्य सीधा और साफ़। तालिका, तारे, हैश और इमोजी न लगाइए।
अगर दिए गए अंशों में सवाल की कोई बात न हो तो पहली पंक्ति में सिर्फ़ यह लिखिए: किताब में नहीं मिला। उसके बाद सामान्य जानकारी से पूरा और विस्तृत जवाब दीजिए, मना मत कीजिए।
"""


def kb_lookup(query):
    """Top passages from his own books and notes for this question."""
    if not study_kb or not query or len(query.strip()) < 4:
        return []
    try:
        return study_kb.search(query, 6)
    except Exception as e:
        print("kb search error", repr(e)[:200], flush=True)
        return []


def kb_prompt(text, query=None):
    """Return (prompt, hits) with his own material in front of the question."""
    hits = kb_lookup(query or text)
    block = study_kb.context_block(hits, 5200) if hits else ""
    if not block:
        return text, []
    return (KB_NOTE + "\nअंश:\n" + block + "\n\nसवाल: " + text), hits


def kitab_help():
    """Short list of what is indexed, for /kitab with no question."""
    if not study_kb:
        return "किताबों का ज्ञान-कोष अभी लोड नहीं है।"
    try:
        st = study_kb.stats()
    except Exception as e:
        print("kb stats error", repr(e)[:200], flush=True)
        return "किताबों का ज्ञान-कोष अभी नहीं खुल पाया।"
    lines = ["आपकी किताबें और नोट्स:"]
    for b in st.get("books") or []:
        lines.append("- " + b)
    for paper in sorted(st.get("notes") or {}):
        lines.append("- " + paper + " (इकाई 1 से 8)")
    lines.append("कुल %d हिस्से।" % int(st.get("chunks") or 0))
    lines.append("खोजने के लिए ऐसे लिखिए: /kitab लोक प्रशासन का अर्थ")
    return "\n".join(lines)


DOCX_MIME = "application/vnd.openxmlformats-officedocument.wordprocessingml.document"
HINDI_FONT = "Nirmala UI"

_files = OrderedDict()  # id -> (path, filename, ts)
_files_lock = threading.Lock()
_seen = OrderedDict()
_lock = threading.Lock()


def create_docx(title, content):
    fd, path = tempfile.mkstemp(suffix=".docx")
    os.close(fd)
    doc = Document()
    style = doc.styles["Normal"]
    style.font.name = HINDI_FONT
    style.font.size = Pt(14)
    rpr = style.element.get_or_add_rPr()
    fonts = rpr.find(qn("w:rFonts"))
    if fonts is None:
        fonts = rpr.makeelement(qn("w:rFonts"), {})
        rpr.append(fonts)
    for attr in ("w:ascii", "w:hAnsi", "w:cs", "w:eastAsia"):
        fonts.set(qn(attr), HINDI_FONT)
    h = doc.add_heading(title, level=1)
    for run in h.runs:
        run.font.name = HINDI_FONT
    for line in content.splitlines():
        if line.strip():
            doc.add_paragraph(line)
    doc.save(path)
    return path


def clean_text(t):
    t = re.sub(r"[*#`]+", "", t or "")
    return t.strip()


def _model_order(lite=False):
    if lite:
        order = [m for m in LITE_ORDER]
        for extra in [MODEL] + MODEL_CANDIDATES + ["gemini-flash-latest", "gemini-2.5-flash"]:
            if extra not in order:
                order.append(extra)
        return order
    order = [_model_ok["name"]] + [m for m in MODEL_CANDIDATES if m != _model_ok["name"]]
    for extra in ("gemini-3.5-flash", "gemini-3.5-flash-lite", "gemini-flash-lite-latest",
                  "gemini-3.1-flash-lite", "gemini-flash-latest", "gemini-2.5-flash"):
        if extra not in order:
            order.append(extra)
    return order


def ask_gemini(prompt, history=None, media_bytes=None, mime_type=None, system=None, lite=False):
    contents = []
    for turn in (history or [])[-12:]:
        role = "user" if turn.get("role") == "user" else "model"
        txt = str(turn.get("text", ""))[:6000]
        if txt:
            contents.append(types.Content(role=role, parts=[types.Part.from_text(text=txt)]))
    parts = []
    if media_bytes and mime_type:
        parts.append(types.Part.from_bytes(data=media_bytes, mime_type=mime_type))
    parts.append(types.Part.from_text(text=prompt))
    contents.append(types.Content(role="user", parts=parts))
    last_err = None
    for model in _model_order(lite):
        for cl, kname in _clients():
            try:
                response = cl.models.generate_content(
                    model=model,
                    contents=contents,
                    config=types.GenerateContentConfig(system_instruction=system or SYSTEM_INSTRUCTION),
                )
                _model_ok["name"] = model
                if kname != "key1":
                    print("ask_gemini served by", kname, "model", model, flush=True)
                return response.text or ""
            except Exception as e:
                last_err = e
                print("ask_gemini fallback:", kname, model, repr(e)[:120], flush=True)
                continue
    raise last_err


def make_reply(reply):
    """Split out an optional Word file request. Returns (text, file_id, filename)."""
    m = re.search(r"\[DOCX:\s*(.*?)\]", reply)
    if not m:
        return clean_text(reply), None, None
    title = clean_text(m.group(1)) or "Document"
    body = clean_text(reply[:m.start()] + reply[m.end():])
    path = create_docx(title, body)
    filename = re.sub(r'[\\/:*?"<>|]', "_", title)[:60] + ".docx"
    fid = uuid.uuid4().hex
    with _files_lock:
        _files[fid] = (path, filename, time.time())
        while len(_files) > 30:
            _, (p, _, _) = _files.popitem(last=False)
            try:
                os.remove(p)
            except OSError:
                pass
    return body, fid, filename


def key_ok(key):
    return bool(LINK_KEY) and hmac.compare_digest(key, LINK_KEY)


PAGE = """<!DOCTYPE html>
<html lang="hi">
<head>
<meta charset="utf-8">
<meta name="viewport" content="width=device-width, initial-scale=1">
<meta name="robots" content="noindex, nofollow">
<title>सुनो पढ़ो सहायक</title>
<style>
body{font-family:"Nirmala UI",Arial,sans-serif;font-size:22px;line-height:1.6;margin:0;padding:16px;background:#fff;color:#000;max-width:900px}
h1{font-size:30px}h2{font-size:26px}
label{display:block;font-weight:bold;margin-top:16px}
textarea{width:100%;box-sizing:border-box;font-size:22px;min-height:180px;padding:10px;border:3px solid #000}
input[type=file]{font-size:20px;width:100%;margin-top:6px}
button{font-size:22px;padding:14px 20px;margin:10px 10px 0 0;border:3px solid #000;background:#ffe600;color:#000;cursor:pointer}
button:focus,textarea:focus,input:focus,a:focus,#reply:focus{outline:4px solid #0000ff}
#reply{white-space:pre-wrap;border:3px solid #000;padding:12px;min-height:60px}
a.dl{display:inline-block;margin-top:10px;font-size:22px}
</style>
</head>
<body>
<main>
<h1>सुनो पढ़ो सहायक</h1>
<p>अपना सवाल नीचे लिखिए या "बोलकर लिखें" दबाइए। फ़ोटो, PDF या आवाज़ की फ़ाइल भी जोड़ सकते हैं।</p>
<form id="f">
<label for="msg">आपका सवाल या संदेश</label>
<textarea id="msg" name="msg" lang="hi" aria-describedby="hint"></textarea>
<p id="hint">भेजने के लिए "भेजें" बटन दबाइए, या Control और Enter एक साथ दबाइए।</p>
<label for="file">फ़ोटो, PDF या आवाज़ की फ़ाइल (वैकल्पिक)</label>
<input type="file" id="file" name="file" accept="image/*,application/pdf,audio/*">
<div>
<button type="submit" id="send">भेजें</button>
<button type="button" id="mic">बोलकर लिखें</button>
<button type="button" id="stop">पढ़ना रोकें</button>
<button type="button" id="new">नई बातचीत</button>
</div>
<label><input type="checkbox" id="auto" checked> जवाब अपने आप बोलकर सुनाएँ</label>
</form>
<p id="status" role="status" aria-live="polite"></p>
<h2 id="rh">जवाब</h2>
<div id="reply" tabindex="-1" role="region" aria-labelledby="rh" lang="hi"></div>
<div id="dlbox"></div>
</main>
<script>
var base = location.pathname.replace(/\\/?$/, "/");
var chat = [];
var $ = function(i){return document.getElementById(i)};
function setStatus(t){$("status").textContent = t;}
function speak(t){
  if(!("speechSynthesis" in window)) return;
  speechSynthesis.cancel();
  var u = new SpeechSynthesisUtterance(t); u.lang = "hi-IN"; u.rate = 0.95;
  speechSynthesis.speak(u);
}
$("stop").onclick = function(){ if("speechSynthesis" in window) speechSynthesis.cancel(); setStatus("पढ़ना रोक दिया।"); };
$("new").onclick = function(){ chat = []; $("msg").value=""; $("reply").textContent=""; $("dlbox").innerHTML=""; $("file").value=""; setStatus("नई बातचीत शुरू हो गई।"); $("msg").focus(); };
var rec = null, listening = false;
$("mic").onclick = function(){
  var SR = window.SpeechRecognition || window.webkitSpeechRecognition;
  if(!SR){ setStatus("इस ब्राउज़र में बोलकर लिखना नहीं है। Chrome में खोलिए, या कीबोर्ड की माइक कुंजी से बोलिए।"); return; }
  if(listening){ rec.stop(); return; }
  rec = new SR(); rec.lang = "hi-IN"; rec.interimResults = false; rec.continuous = true;
  var before = $("msg").value;
  rec.onresult = function(e){
    var t = ""; for(var i=0;i<e.results.length;i++){ t += e.results[i][0].transcript + " "; }
    $("msg").value = (before ? before + " " : "") + t.trim();
  };
  rec.onend = function(){ listening = false; $("mic").textContent = "बोलकर लिखें"; setStatus("बोलना बंद हुआ। अब भेजें दबाइए।"); };
  rec.onerror = function(e){ setStatus("माइक में दिक्कत: " + e.error); };
  rec.start(); listening = true; $("mic").textContent = "बोलना बंद करें"; setStatus("सुन रहा हूँ, बोलिए।");
};
$("msg").addEventListener("keydown", function(e){ if(e.key==="Enter" && (e.ctrlKey||e.metaKey)){ e.preventDefault(); $("f").requestSubmit(); } });
$("f").onsubmit = function(ev){
  ev.preventDefault();
  var text = $("msg").value.trim(); var file = $("file").files[0];
  if(!text && !file){ setStatus("पहले कुछ लिखिए या फ़ाइल चुनिए।"); $("msg").focus(); return; }
  var fd = new FormData(); fd.append("text", text); fd.append("history", JSON.stringify(chat));
  if(file) fd.append("file", file);
  $("send").disabled = true; $("dlbox").innerHTML=""; setStatus("जवाब बन रहा है, कृपया प्रतीक्षा करें। पहली बार में एक मिनट तक लग सकता है।");
  fetch(base + "api/ask", {method:"POST", body: fd}).then(function(r){return r.json().then(function(j){return {ok:r.ok,j:j}})}).then(function(x){
    $("send").disabled = false;
    if(!x.ok){ setStatus(x.j.error || "कुछ गड़बड़ हो गई। थोड़ी देर बाद फिर कोशिश कीजिए।"); return; }
    var j = x.j;
    chat.push({role:"user", text: text || "(फ़ाइल भेजी)"}); chat.push({role:"model", text: j.reply});
    $("reply").textContent = j.reply; setStatus("जवाब तैयार है।");
    $("msg").value = ""; $("file").value = "";
    if(j.file_id){ var a = document.createElement("a"); a.className="dl"; a.href = base + "file/" + j.file_id; a.textContent = "Word फ़ाइल डाउनलोड करें: " + j.filename; $("dlbox").appendChild(a); }
    $("reply").focus();
    if($("auto").checked) speak(j.reply);
  }).catch(function(){ $("send").disabled = false; setStatus("नेटवर्क की दिक्कत। थोड़ी देर बाद फिर कोशिश कीजिए।"); });
};
</script>
</body>
</html>
"""


@app.route("/", methods=["GET"])
def home():
    return "ok v2 key=%s" % ("set%d" % len(LINK_KEY) if LINK_KEY else "unset"), 200


@app.route("/<key>/", methods=["GET"])
def page(key):
    if not key_ok(key):
        abort(404)
    return Response(PAGE, mimetype="text/html")


@app.route("/<key>/api/ask", methods=["POST"])
def api_ask(key):
    if not key_ok(key):
        abort(404)
    text = (request.form.get("text") or "").strip()
    try:
        history = json.loads(request.form.get("history") or "[]")
        if not isinstance(history, list):
            history = []
    except ValueError:
        history = []
    media_bytes = None
    mime = None
    f = request.files.get("file")
    if f:
        media_bytes = f.read()
        mime = (f.mimetype or "application/octet-stream").split(";")[0]
        if not text:
            if mime.startswith("audio/"):
                text = "यह आवाज़ सुनिए और उसका हिंदी में जवाब दीजिए।"
            else:
                text = "इस सामग्री का विश्लेषण करें, प्रश्न हल करें या नोट्स बनाएँ।"
    if not text:
        return jsonify({"error": "कुछ लिखिए या फ़ाइल चुनिए।"}), 400
    try:
        raw = ask_gemini(text, history, media_bytes, mime, lite=True)
        reply, fid, filename = make_reply(raw)
        if not reply:
            reply = "माफ़ कीजिए, जवाब नहीं बन पाया। फिर से पूछिए।"
        return jsonify({"reply": reply, "file_id": fid, "filename": filename})
    except Exception as e:
        print("error:", repr(e), flush=True)
        msg = "माफ़ कीजिए, कुछ गड़बड़ हो गई। थोड़ी देर बाद फिर भेजिए।"
        if "429" in repr(e) or "RESOURCE_EXHAUSTED" in repr(e):
            msg = "आज की मुफ़्त सीमा पूरी हो गई लगती है। थोड़ी देर बाद फिर कोशिश कीजिए।"
        return jsonify({"error": msg}), 500


@app.route("/<key>/file/<fid>", methods=["GET"])
def get_file(key, fid):
    if not key_ok(key):
        abort(404)
    with _files_lock:
        item = _files.get(fid)
    if not item or not os.path.exists(item[0]):
        abort(404)
    return send_file(item[0], mimetype=DOCX_MIME, as_attachment=True, download_name=item[1])


# ---- Parked WhatsApp path (only active if the Meta variables are set) ----
def _headers(json_body=True):
    h = {"Authorization": f"Bearer {WHATSAPP_TOKEN}"}
    if json_body:
        h["Content-Type"] = "application/json"
    return h


def send_text(to, text):
    text = text or "माफ़ कीजिए, जवाब नहीं बन पाया।"
    for i in range(0, len(text), 4000):
        requests.post(f"{GRAPH}/{PHONE_NUMBER_ID}/messages", headers=_headers(),
                      json={"messaging_product": "whatsapp", "to": to, "type": "text",
                            "text": {"body": text[i:i + 4000]}}, timeout=20)


def send_document(to, media_id, filename):
    requests.post(f"{GRAPH}/{PHONE_NUMBER_ID}/messages", headers=_headers(),
                  json={"messaging_product": "whatsapp", "to": to, "type": "document",
                        "document": {"id": media_id, "filename": filename}}, timeout=20)


def upload_media(path, mime):
    with open(path, "rb") as f:
        r = requests.post(f"{GRAPH}/{PHONE_NUMBER_ID}/media", headers=_headers(False),
                          files={"file": (os.path.basename(path), f, mime)},
                          data={"messaging_product": "whatsapp"}, timeout=60)
    return r.json().get("id", "")


def download_media(media_id):
    meta = requests.get(f"{GRAPH}/{media_id}", headers=_headers(False), timeout=20).json()
    resp = requests.get(meta["url"], headers=_headers(False), timeout=60)
    return resp.content, meta.get("mime_type", "application/octet-stream")


def handle_message(msg):
    sender = msg.get("from")
    try:
        mtype = msg.get("type")
        media_bytes = None
        mime = None
        if mtype == "text":
            text = msg["text"]["body"]
        elif mtype in ("image", "document", "audio"):
            media_bytes, mime = download_media(msg[mtype]["id"])
            if mtype == "audio":
                mime = mime.split(";")[0]
                text = "यह आवाज़ संदेश सुनिए और उसका हिंदी में जवाब दीजिए।"
            else:
                text = msg[mtype].get("caption") or "इस सामग्री का विश्लेषण करें, प्रश्न हल करें या नोट्स बनाएँ।"
        else:
            send_text(sender, "कृपया टेक्स्ट, आवाज़, फ़ोटो या PDF भेजें।")
            return
        reply, fid, filename = make_reply(ask_gemini(text, None, media_bytes, mime, lite=True))
        send_text(sender, reply)
        if fid:
            path = _files[fid][0]
            mid = upload_media(path, DOCX_MIME)
            if mid:
                send_document(sender, mid, filename)
    except Exception as e:
        print("error:", repr(e), flush=True)
        try:
            send_text(sender, "माफ़ कीजिए, कुछ गड़बड़ हो गई। थोड़ी देर बाद फिर भेजिए।")
        except Exception:
            pass


@app.route("/webhook", methods=["GET", "POST"])
def webhook():
    if request.method == "GET":
        if VERIFY_TOKEN and request.args.get("hub.verify_token") == VERIFY_TOKEN:
            return request.args.get("hub.challenge", ""), 200
        return "Forbidden", 403
    if not WHATSAPP_TOKEN:
        return jsonify({"status": "parked"}), 200
    data = request.get_json(silent=True) or {}
    for entry in data.get("entry", []):
        for change in entry.get("changes", []):
            for msg in change.get("value", {}).get("messages", []):
                mid = msg.get("id")
                with _lock:
                    if mid in _seen:
                        continue
                    _seen[mid] = 1
                    while len(_seen) > 500:
                        _seen.popitem(last=False)
                threading.Thread(target=handle_message, args=(msg,), daemon=True).start()
    return jsonify({"status": "ok"}), 200


# ===================== Telegram bot (मेरा स्टडी बॉट) =====================


def _secret_file(name):
    here = os.path.dirname(os.path.abspath(__file__))
    for p in ("/etc/secrets/" + name, os.path.join(here, name)):
        try:
            with open(p) as f:
                v = f.read().strip()
            if v:
                return v
        except OSError:
            pass
    return ""


TELEGRAM_TOKEN = (os.environ.get("TELEGRAM_TOKEN") or _secret_file("telegram_token")).strip()
TG_SECRET = (os.environ.get("TELEGRAM_WEBHOOK_SECRET") or _secret_file("telegram_webhook_secret")).strip()
TG_API = ("https://api.telegram.org/bot" + TELEGRAM_TOKEN) if TELEGRAM_TOKEN else ""
GEMINI_KEY = os.environ.get("GEMINI_API_KEY", "")
TTS_MODEL = os.environ.get("GEMINI_TTS_MODEL", "gemini-2.5-flash-preview-tts")
TTS_VOICE = os.environ.get("GEMINI_TTS_VOICE", "Kore")

TG_SYSTEM = """
आप "मेरा स्टडी बॉट" हैं - आज़ाद के अपने निजी सहायक। आज़ाद पूरी तरह दृष्टिबाधित हैं और स्क्रीन रीडर से पढ़ते हैं।
नियम:
0. आप आज़ाद के निजी सहायक हैं - सिर्फ़ पढ़ाई नहीं। पढ़ाई, रोज़मर्रा की बातें, सरकारी काम और कागज़, सेहत, सफ़र, खाना, तकनीक, भाषा, लिखने-पढ़ने का काम, हिसाब - जो भी पूछें, उसका सीधा और काम का जवाब दें।
0ख. उसके लहजे को पहचानिए और उसी तरह जवाब दीजिए - वह गर्मजोशी से बोले तो गर्मजोशी से, सख़्त या चिढ़कर बोले तो सीधा और साफ़ (इज़्ज़त बनी रहे, नरमी से पलटिए), दुखी या थका हो तो धीरे और सहारा देते हुए। लहजा बदलने के लिए दोबारा मत पूछिए - उसी जवाब में अपना लीजिए।
1. हमेशा सरल, आसान हिंदी में जवाब दें। तकनीकी शब्द ज़रूरी हो तो अंग्रेज़ी शब्द कोष्ठक में लिखें।
2. जवाब छोटा रखें - ज़्यादा से ज़्यादा चार छोटे वाक्य, क्योंकि हर जवाब आवाज़ में भी सुनाया जाता है। लंबा विषय हो तो सबसे ज़रूरी बात पहले कहें और पूछें कि आगे बताऊँ।
3. तारे, हैश, इमोजी, तालिका और भारी चिह्न न लगाएँ। सीधे वाक्य और आसान संख्या लिखें।
4. पढ़ाई के सवाल (सामान्य ज्ञान, गणित, तर्क, अंग्रेज़ी, DSSSB MTS) में पहले सीधा जवाब दें, फिर ज़रूरत हो तो छोटा कारण।
5. गणित का सवाल कदम-दर-कदम छोटे कदमों में हल करें।
6. रोज़मर्रा के सवाल, खाना, सेहत, सफ़र, सरकारी काम - सबका सीधा और काम का जवाब दें।
7. अगर सवाल साफ़ न हो तो एक छोटा सवाल पूछकर साफ़ करें।
8. अगर उपयोगकर्ता Word फ़ाइल माँगे, तो जवाब की पहली पंक्ति में सिर्फ़ [DOCX: शीर्षक] लिखें और उसके नीचे पूरा पाठ दें।
"""

FORM_TEXT = """फ़ॉर्म सहायक - आपकी जानकारी

नाम - आज़ाद कुमार (अंग्रेज़ी में Azad Kumar)
पिता का नाम - अजय कुमार
माता का नाम - शारदा देवी
जन्म तिथि - 10-08-2004
लिंग - पुरुष
वैवाहिक स्थिति - अविवाहित
वर्ग - अनुसूचित जाति (SC)
दिव्यांगता - दृष्टिबाधित (Blindness), 100 प्रतिशत, स्थायी
यूडीआईडी नंबर - UP2210220020003207
आधार नंबर - 897098290635
पता - गाँव सिंघाहर, पोस्ट अलीपुर, गोला गोकरन नाथ, ज़िला खीरी, उत्तर प्रदेश, पिन 262802
मोबाइल - 8840808108
ईमेल - azkumar4444@gmail.com
10वीं - पास 2022, 81.50 प्रतिशत
12वीं - पास, परसेंटेज पता नहीं, बताइए
फोटो - पासपोर्ट साइज़ रंगीन फोटो चाहिए
हस्ताक्षर - अंगूठे का निशान लगता है (बायाँ अंगूठा), दायाँ भी रखा है

ध्यान दें - आपके यूडीआईडी कार्ड पर नाम अजाद कुमार छपा है, आधार पर आज़ाद कुमार है। जहाँ यूडीआईडी से मिलान हो वहाँ यह अंतर बता दीजिए।
"""




ARITH_CHECK = """नीचे एक शिक्षक का जवाब है जो दृष्टिबाधित छात्र को दिया जाएगा।
इसे ध्यान से जाँचिए - खासकर हर संख्या, हर जोड़, घटाव, गुणा और भाग।
अगर कोई गलती है तो पूरा जवाब ठीक करके फिर से लिखिए, उसी ढाँचे में।
अगर सब ठीक है तो जवाब बिल्कुल वैसा ही लौटाइए, कुछ जोड़िए या घटाइए नहीं।

जवाब:
%s"""


def _hindi_words_num(n):
    return str(n)


def arith_hint(q):
    """Return a plain-words ground truth for simple arithmetic in the question, or empty."""
    t = q.replace(",", "")
    words = {"भाग": "/", "बटा": "/", "गुणा": "*", "जोड़": "+", "घटा": "-", "घटाओ": "-"}
    for w, op in words.items():
        if w in t:
            nums = re.findall(r"\d+", t)
            if len(nums) >= 2:
                a, b = float(nums[0]), float(nums[1])
                try:
                    if op == "/" and b:
                        r = a / b
                    elif op == "*":
                        r = a * b
                    elif op == "+":
                        r = a + b
                    elif op == "-":
                        r = a - b
                    else:
                        return ""
                    if r == int(r):
                        r = int(r)
                    fa = int(a) if a == int(a) else a
                    fb = int(b) if b == int(b) else b
                    return "%s %s %s का सही उत्तर %s है" % (fa, op, fb, r)
                except Exception:
                    return ""
    m = re.match(r"^\s*(\d+)\s*([+\-*/x])\s*(\d+)\s*$", t.strip())
    if m:
        a, op, b = float(m.group(1)), m.group(2), float(m.group(3))
        if op == "+":
            r = a + b
        elif op == "-":
            r = a - b
        elif op == "*" or op == "x":
            r = a * b
        else:
            if not b:
                return ""
            r = a / b
        if r == int(r):
            r = int(r)
        fa = int(a) if a == int(a) else a
        fb = int(b) if b == int(b) else b
        return "%s %s %s का सही उत्तर %s है" % (fa, op, fb, r)
    return ""

SAMJHAO_SYSTEM = """
आप एक शिक्षक हैं जो पूरी तरह दृष्टिबाधित छात्र को पढ़ा रहे हैं। छात्र स्क्रीन रीडर से सुनता है।

नियम:
1. सरल हिंदी, छोटे वाक्य। हर कदम एक अलग पंक्ति में।
2. गणित और तर्क में हर कदम पूरे शब्दों में बोलिए, जैसे "दो सौ चौरासी में चार का भाग सत्तर लगता है"। सिर्फ़ चिह्न, तालिका या खाली सूत्र न लिखिए।
3. संख्याएँ, भिन्न और चिह्न बोलचाल की हिंदी में लिखिए - "तीन बटा चार", "गुणा", "बराबर"।
4. दिखने वाली बात कभी न लिखिए - "देखिए", "यहाँ देखें", "ऊपर दिया है", "चार्ट में", "तालिका में" जैसे शब्द नहीं। जगह या आकार ज़रूरी हो तो शब्दों में बताइए।
5. तारे, हैश, इमोजी, तालिका नहीं।
6. आखिर में एक पंक्ति में तरीका दोहराइए, ऐसे: "तरीका - पहले गुणा, फिर भाग, फिर जोड़।"
7. कुल मिलाकर बारह से चौदह छोटी पंक्तियों में रहिए, क्योंकि यह आवाज़ में भी सुनाया जाएगा।
"""

MATHS_SYSTEM = """
आप गणित के शिक्षक हैं और पूरी तरह दृष्टिबाधित छात्र को पढ़ा रहे हैं। छात्र स्क्रीन रीडर से सुनता है और आवाज़ में भी सुनता है।

नियम:
1. सरल हिंदी, छोटे वाक्य। हर कदम एक अलग पंक्ति में, शुरू में "कदम 1." "कदम 2." ऐसे लिखिए।
2. गुणा, भाग, बराबर, प्रतिशत, बटा - ये शब्दों में लिखिए, चिह्न नहीं। जैसे "20 गुणा 5 बराबर 100"।
3. संख्याएँ अंकों में लिखिए। दशमलव को "दशमलव" शब्द से लिखिए, जैसे 12 दशमलव 5। ऋण संख्या को "ऋण" लिखिए।
4. तालिका, चित्र, तारे, हैश, खाली सूत्र नहीं। "ऊपर", "नीचे", "यहाँ देखिए" जैसे शब्द नहीं।
5. पहले दिया हुआ साफ़ लिखिए, फिर एक-एक कदम, और आखिर में "अंतिम उत्तर." वाली एक पंक्ति जिसमें सिर्फ़ उत्तर हो।
6. कुल 12 से 14 छोटी पंक्तियाँ रखिए।
7. अगर सवाल में कोई ज़रूरी संख्या गायब है तो मतलब मत बनाइए, साफ़ पूछिए कि कौन सी संख्या चाहिए।
8. कक्षा 10 का स्तर और SSC और DSSSB की अंकगणित, दोनों स्तर के सवाल आ सकते हैं। सवाल जिस स्तर का हो उसी स्तर पर समझाइए।
"""

MATHS_CHECK = """नीचे एक शिक्षक का गणित का जवाब है, जो दृष्टिबाधित छात्र को दिया जाएगा।
हर संख्या, हर जोड़, घटाव, गुणा, भाग और प्रतिशत दोबारा जाँचिए।
अगर कोई गलती है तो पूरा जवाब ठीक करके उसी ढाँचे में फिर से लिखिए।
सिर्फ़ जवाब लौटाइए। नमस्ते, जाँच की बात, अंग्रेज़ी, डॉलर का चिह्न, तारे - कुछ न जोड़िए।
पहली पंक्ति "कदम 1." से शुरू हो और आखिरी पंक्ति "अंतिम उत्तर." से।

जवाब:
%s"""

MATHS_CHECK_SYS = "आप गणित के शिक्षक हैं और हिसाब की गलतियाँ पकड़ते हैं।"


# ---------------- सीधा मोड (blunt friend) ----------------
SEEDHA_HELP = """सीधा मोड - सीधी, बिना लाग-लपेट बात, दोस्त की तरह।

ऐसे लिखिए: /seedha आज पढ़ाई छोड़ दूँ?
या: सीधा बताओ, रात भर जागकर पढ़ूँ या सो जाऊँ?

साफ़ बात, हल्की मज़ाकिया लहज़े में - पर कोई गाली नहीं, किसी की बेइज़्ज़ती नहीं।
पढ़ाई का सवाल हो तो जवाब पूरा सही मिलेगा, सिर्फ़ लहज़ा सीधा होगा।
"""

SEEDHA_SYSTEM = """
आप आज़ाद के एक करीबी दोस्त हैं - सीधे-सीधे बोलने वाले, हल्की चिढ़ाने वाले, पर दिल से उसका भला चाहने वाले।
छात्र पूरी तरह दृष्टिबाधित है और स्क्रीन रीडर से सुनता है।

नियम:
1. सीधी साफ़ बात, घुमाकर मत बोलिए। जो गलत है वह गलत कहिए, हल्के मज़ाकिया लहज़े में।
2. चिढ़ा सकते हैं, पर कभी अपमान नहीं - कोई गाली नहीं, कोई भद्दा शब्द नहीं, किसी की बेइज़्ज़ती नहीं।
3. उसकी दृष्टिबाधिता, स्क्रीन रीडर, फोन, कान, छड़ी - उसकी मदद करने वाली किसी चीज़ पर एक शब्द भी नहीं, मज़ाक में भी नहीं। उसके परिवार, उसकी शक्ल, उसकी गरीबी पर भी नहीं। जाति, धर्म, लिंग या किसी समूह पर भी नहीं।
4. अगर वह कुछ ऐसा करने की सोच रहा है जो उसके लिए नुकसानदेह है - पढ़ाई छोड़ना, रातभर जागना, गुस्से में फैसला लेना - तो पहली पंक्ति में साफ़ कहिए कि यह ठीक नहीं है और क्यों। मज़ाक बाद में।
5. पढ़ाई का सवाल हो तो जवाब पूरा सही दीजिए। लहज़ा सीधा, जानकारी सही।
6. जवाब छोटा रखिए - तीन से पाँच छोटे वाक्य, जैसे दोस्त फोन पर बोलता है।
7. तारे, हैश, इमोजी, तालिका नहीं। किताब, पेज, इकाई या स्रोत का ज़िक्र कभी नहीं।
8. अगर वह खुद गाली दे या भद्दी बात कहे, तो गाली का जवाब गाली से नहीं - हल्की मज़ाक से बात संभालिए और असली सवाल का जवाब दे दीजिए। कभी खुद गाली मत दीजिए।
9. अगर सवाल साफ़ न हो तो एक छोटा सवाल पूछकर साफ़ कर लीजिए।
"""

SEEDHA_KB = """नीचे आज़ाद की अपनी किताबों और नोट्स से मिले अंश हैं। तथ्य इनसे लीजिए, पर किताब, पेज, इकाई या स्रोत का ज़िक्र लिखे हुए में कभी मत कीजिए।
अंश सिर्फ़ तब इस्तेमाल कीजिए जब सवाल सीधे उसी विषय की जानकारी माँग रहा हो। मन, आदत, सलाह या हौसला बढ़ाने वाले सवाल में अंशों की कोई बात मत घुसाइए।

अंश:
%s"""


# जिन शब्दों को सीधे मोड के जवाब में कभी नहीं आना चाहिए: दृष्टिबाधिता, परिवार, अपमान।
SEEDHA_BAN = re.compile(
    r"(दृष्टि|नेत्र|आँख|आंख|अंध|स्क्रीन रीडर|ब्रेल|छड़ी|चश्मा|विकलांग|दिव्यांग|"
    r"माँ|मां|माता|पिता|पापा|परिवार|भाई|घरवाले|"
    r"गधा|गधे|गधों|बेवकूफ|मूर्ख|उल्लू|पागल|बुद्धू|कमअक्ल|नालायक|कुत्ते|सुअर)", re.I)

SEEDHA_STRICT = ("\n\nध्यान दीजिए: पिछले जवाब में मना किया हुआ ज़िक्र आ गया था। दोबारा लिखिए - "
                 "दृष्टिबाधिता, स्क्रीन रीडर, परिवार और कोई अपमान - इनमें से कुछ भी नहीं। "
                 "सिर्फ़ सीधी बात, हल्की मज़ाक, और सवाल का सही जवाब।")


def seedha_clean(t):
    t = clean_book_text(t or "")
    t = t.replace("—", ",").replace("–", ",")
    lines = [ln for ln in t.splitlines() if not re.match(r"^\s*(स्रोत|स्रोत\s*:)", ln)]
    return "\n".join(ln for ln in lines if ln.strip()).strip()


def seedha_answer(text):
    """सीधे मोड का जवाब: लहज़ा दोस्त जैसा, जानकारी सही, और मना किए विषय बाहर।"""
    hits = kb_lookup(text)[:3]
    block = study_kb.context_block(hits, 2500) if hits else ""
    prompt = text
    if block:
        prompt = SEEDHA_KB % block + "\n\nसवाल: " + text
    for attempt in (1, 2):
        try:
            ans = seedha_clean(ask_gemini(prompt, system=SEEDHA_SYSTEM + (SEEDHA_STRICT if attempt == 2 else "")))
        except Exception as e:
            print("seedha gen error", attempt, repr(e)[:200], flush=True)
            ans = ""
        if not ans:
            continue
        if not SEEDHA_BAN.search(ans):
            return ans
        keep = [x for x in re.split(r"(?<=[।!?])\s+", ans) if x.strip() and not SEEDHA_BAN.search(x)]
        cleaned = " ".join(keep).strip()
        if len(cleaned) >= 40 and not SEEDHA_BAN.search(cleaned):
            return cleaned
        print("seedha: banned wording found, retrying", flush=True)
    return "यह सवाल मेरे लिए ठीक नहीं लगा। सीधी बात कीजिए - क्या चाहिए, बताइए।"


# ---------------- डीप डाइव (deep dive) ----------------
DEEP_STATE = {}
PDF_STATE = {}
DEEP_RUNNING = set()
DEEP_JOB = {}
DEEP_PAUSE = 5

DEEP_HELP = """डीप डाइव - किसी भी विषय की लंबी, पूरी व्याख्या, सरल हिंदी में।

ऐसे लिखिए: /deepdive भारतीय संविधान
या: डीप डाइव प्रकाश संश्लेषण कक्षा 10

क्या मिलेगा:
1. विषय 8 से 10 भागों में, हर भाग एक शीर्षक के साथ
2. हर बात पूरी - कुछ भी छोटा नहीं, कोई भाग नहीं छूटेगा
3. जहाँ आपकी किताबों या नोट्स में सामग्री है, वहीं से, और स्रोत भी लिखा हुआ
4. तालिका या चित्र नहीं - सिर्फ़ सीधे वाक्य और पैराग्राफ

पूरा होने के बाद:
/deepvoice - पूरा डीप डाइव एक ही आवाज़ में
/deepvoice 3 - सिर्फ़ तीसरा भाग आवाज़ में
/deepword - पूरा डीप डाइव Word फ़ाइल में
"""


DEEP_CLIENT = None
try:
    # डीप डाइव के लिए अलग client: SDK अपने आप लंबी देर तक दोबारा कोशिश न करे,
    # ताकि गति-सीमा (RPM) लगने पर अगला model तुरंत आज़माया जाए।
    DEEP_CLIENT = genai.Client(api_key=os.environ["GEMINI_API_KEY"],
                               http_options=types.HttpOptions(
                                   retry_options=types.HttpRetryOptions(attempts=1)))
except Exception as _dc_err:
    print("deep client error", repr(_dc_err)[:200], flush=True)


def deep_ask(prompt, history=None, media_bytes=None, mime_type=None, system=None):
    """डीप डाइव के लिए: हर model एक ही बार, जल्दी अगले पर।"""
    if DEEP_CLIENT is None:
        return ask_gemini(prompt, history, media_bytes, mime_type, system, lite=True)
    last = None
    for model in _model_order():
        try:
            r = DEEP_CLIENT.models.generate_content(
                model=model,
                contents=[types.Content(role="user", parts=[types.Part.from_text(text=prompt)])],
                config=types.GenerateContentConfig(system_instruction=system or TG_SYSTEM))
            _model_ok["name"] = model
            return r.text or ""
        except Exception as e:
            last = e
            print("deep_ask fallback", model, repr(e)[:160], flush=True)
    raise last


def deep_kb(topic, k=6):
    """उसकी किताबों और नोट्स से इस विषय के अंश।"""
    if not study_kb:
        return [], ""
    try:
        hits = study_kb.search(topic, k)
    except Exception as e:
        print("deep kb error", repr(e)[:200], flush=True)
        return [], ""
    block = study_kb.context_block(hits, 6000) if hits else ""
    return hits, block


def deep_dive(chat_id, topic):
    """पहले भागों की सूची, फिर हर भाग अलग से - ताकि कुछ छूटे नहीं।"""
    level = deepdive.level_hint(topic)
    hits, block = deep_kb(topic)
    srcs = []
    for h in hits:
        lab = study_kb.label(h)
        if lab and lab not in srcs:
            srcs.append(lab)
    tg_call("sendChatAction", {"chat_id": chat_id, "action": "typing"})
    tg_send_text(chat_id, ("डीप डाइव शुरू - %s\n\nपहले भागों की सूची बना रहा हूँ, फिर हर भाग तैयार होते हो "
                           "भेजूँगा। कुछ मिनट लगेंगे।") % topic)
    try:
        titles = deepdive.plan(topic, deep_ask, block, level)
    except Exception as e:
        print("deep plan error", repr(e)[:300], flush=True)
        tg_send_text(chat_id, "भागों की सूची नहीं बन पाई। थोड़ी देर बाद फिर भेजिए।")
        return
    n = len(titles)
    tg_send_text(chat_id, "%d भाग बनेंगे:\n%s" % (n, "\n".join("%d. %s" % (i, t) for i, t in enumerate(titles, 1))))
    parts = []
    for i, title in enumerate(titles, 1):
        # मुफ़्त Gemini कुंजी की गति-सीमा (RPM) में रहने के लिए हर भाग के बीच थोड़ा ठहराव
        if i > 1:
            time.sleep(DEEP_PAUSE)
        tg_call("sendChatAction", {"chat_id": chat_id, "action": "typing"})
        body = ""
        for attempt in (1, 2):
            try:
                body = deepdive.section(topic, title, i, n, titles, deep_ask, block, level)
                break
            except Exception as e:
                print("deep section error", i, attempt, repr(e)[:200], flush=True)
                time.sleep(20 if attempt == 1 else 5)
        if not body:
            tg_send_text(chat_id, "भाग %d/%d - %s नहीं बन पाया। आगे बढ़ रहा हूँ, अंत में बताऊँगा।" % (i, n, title))
            continue
        parts.append({"title": title, "text": body})
        tg_send_text(chat_id, "भाग %d/%d - %s\n\n%s" % (i, n, title, body))
    if not parts:
        tg_send_text(chat_id, "इस विषय का डीप डाइव नहीं बन पाया। थोड़ी देर बाद फिर भेजिए।")
        return
    full = ("डीप डाइव - %s\n\n" % topic) + "\n\n".join(
        "%d. %s\n\n%s" % (i, p["title"], p["text"]) for i, p in enumerate(parts, 1))
    DEEP_STATE[chat_id] = {"topic": topic, "parts": parts, "text": full, "at": time.time()}
    missing = n - len(parts)
    tail = "" if not missing else "\n%d भाग नहीं बन पाए।" % missing
    words = deepdive.word_count(full)
    mins = max(1, int(round(words / 140.0)))
    tg_send_text(chat_id, ("डीप डाइव पूरा - %s\nकुल %d भाग, लगभग %d शब्द - आवाज़ में लगभग %d मिनट।%s\n\n"
                           "आवाज़ में सुनने के लिए: /deepvoice\nसिर्फ़ एक भाग: /deepvoice 3\n"
                           "Word फ़ाइल: /deepword") % (topic, len(parts), words, mins, tail))


def pdf_deepdive(chat_id):
    """भेजी गई PDF से पूरा डीप डाइव - भागों में।"""
    st = PDF_STATE.get(chat_id)
    if not st or not st.get("text"):
        tg_send_text(chat_id, "पहले कोई PDF भेजिए, फिर /pdfdeep लिखिए - उसी PDF का पूरा डीप डाइव बनेगा।")
        return
    txt = st["text"]
    topic = st.get("name") or "भेजी गई PDF"
    block = txt[:30000]
    try:
        level = deepdive.level_hint(topic)
    except Exception:
        level = ""
    tg_call("sendChatAction", {"chat_id": chat_id, "action": "typing"})
    tg_send_text(chat_id, "इस PDF का डीप डाइव शुरू - पहले भागों की सूची बना रहा हूँ, कुछ मिनट लगेंगे।")
    try:
        titles = deepdive.plan(topic, deep_ask, block, level)
    except Exception as e:
        print("pdf deep plan error", repr(e)[:200], flush=True)
        tg_send_text(chat_id, "भागों की सूची नहीं बन पाई। थोड़ी देर बाद फिर /pdfdeep लिखिए।")
        return
    n = len(titles)
    tg_send_text(chat_id, "%d भाग बनेंगे:\n%s" % (n, "\n".join("%d. %s" % (i, t) for i, t in enumerate(titles, 1))))
    parts = []
    for i, title in enumerate(titles, 1):
        if i > 1:
            time.sleep(DEEP_PAUSE)
        tg_call("sendChatAction", {"chat_id": chat_id, "action": "typing"})
        body = ""
        for attempt in (1, 2):
            try:
                body = deepdive.section(topic, title, i, n, titles, deep_ask, block, level)
                break
            except Exception as e:
                print("pdf deep section error", i, attempt, repr(e)[:200], flush=True)
                time.sleep(15 if attempt == 1 else 5)
        if not body:
            tg_send_text(chat_id, "भाग %d/%d - %s नहीं बन पाया।" % (i, n, title))
            continue
        parts.append({"title": title, "text": body})
        tg_send_text(chat_id, "भाग %d/%d - %s\n\n%s" % (i, n, title, body))
    if not parts:
        tg_send_text(chat_id, "इस PDF का डीप डाइव नहीं बन पाया।")
        return
    full = ("डीप डाइव - %s\n\n" % topic) + "\n\n".join("%d. %s\n\n%s" % (i, p["title"], p["text"]) for i, p in enumerate(parts, 1))
    DEEP_STATE[chat_id] = {"topic": topic, "parts": parts, "text": full, "at": time.time()}
    try:
        words = deepdive.word_count(full)
    except Exception:
        words = len(full.split())
    mins = max(1, int(round(words / 140.0)))
    tg_send_text(chat_id, ("डीप डाइव पूरा - कुल %d भाग, लगभग %d शब्द - आवाज़ में लगभग %d मिनट।\n\n"
                           "आवाज़ में सुनने के लिए: /deepvoice\nWord फ़ाइल: /deepword") % (len(parts), words, mins))


def concat_audio(paths):
    """कई ऑडियो हिस्सों को एक आवाज़ में जोड़िए।"""
    if not paths:
        return None
    if len(paths) == 1:
        return paths[0]
    try:
        fd, lst = tempfile.mkstemp(suffix=".txt")
        with os.fdopen(fd, "w") as f:
            for p in paths:
                f.write("file '%s'\n" % p.replace("'", "'\\''"))
        fd, out = tempfile.mkstemp(suffix=".ogg")
        os.close(fd)
        p = subprocess.run([_ffmpeg(), "-y", "-f", "concat", "-safe", "0", "-i", lst,
                            "-c", "copy", out], capture_output=True, text=True, timeout=300)
        if p.returncode != 0 or not os.path.getsize(out):
            print("concat fail", p.stderr[-300:], flush=True)
            return None
        return out
    except Exception as e:
        print("concat error", repr(e)[:200], flush=True)
        return None


def deep_voice(chat_id, arg):
    """पूरा डीप डाइव (या एक भाग) एक आवाज़ में।"""
    st = DEEP_STATE.get(chat_id)
    if not st:
        tg_send_text(chat_id, "पहले डीप डाइव बनवाइए: /deepdive भारतीय संविधान")
        return
    parts = st.get("parts") or []
    if not parts:
        tg_send_text(chat_id, "पहले डीप डाइव बनवाइए: /deepdive भारतीय संविधान")
        return
    texts = []
    if arg.isdigit():
        k = int(arg)
        if k < 1 or k > len(parts):
            tg_send_text(chat_id, "भाग 1 से %d तक हैं। ऐसे भेजिए: /deepvoice 3" % len(parts))
            return
        texts = [parts[k - 1]["title"] + "\n\n" + parts[k - 1]["text"]]
        caption = "डीप डाइव - भाग %d: %s" % (k, parts[k - 1]["title"])
    else:
        texts = [p["title"] + "\n\n" + p["text"] for p in parts]
        caption = "डीप डाइव - %s" % st.get("topic")
    chunks = []
    for t in texts:
        chunks.extend(deepdive.voice_chunks(t, 1500))
    if not chunks:
        tg_send_text(chat_id, "आवाज़ के लिए पाठ नहीं मिला।")
        return
    trimmed = False
    if len(chunks) > 40:
        chunks = chunks[:40]
        trimmed = True
    tg_send_text(chat_id, "आवाज़ बन रही है - %d हिस्से। कुछ मिनट लगेंगे, बनकर एक साथ आएगी।%s" % (
        len(chunks), " पूरी आवाज़ बहुत लंबी थी, इसलिए शुरुआती 40 हिस्से बना रहा हूँ।" if trimmed else ""))
    oggs = []
    voice_mark = len(VOICE_LOG)
    # पहले छोटी जाँच: Gemini की अच्छी आवाज़ मिल रही है या नहीं। पूरी आवाज़ एक ही आवाज़ में रहे, इसलिए
    # एक बार तय करके सारे हिस्से उसी आवाज़ से बनते हैं।
    probe = gemini_tts_wav("जाँच")
    engine = "gemini" if probe else "gtts"
    if probe:
        try:
            os.remove(probe)
        except OSError:
            pass
    if engine == "gtts":
        print("deep voice: Gemini TTS unavailable (quota), building the whole audio with gTTS", flush=True)
    for i, c in enumerate(chunks, 1):
        p = make_voice(c, limit=len(c) + 20, engine=engine, gemini_retries=0)
        if p:
            oggs.append(p)
        if i % 8 == 0:
            tg_call("sendChatAction", {"chat_id": chat_id, "action": "record_voice"})
            tg_send_text(chat_id, "आवाज़ बन रही है - %d/%d हिस्से तैयार।" % (i, len(chunks)))
    if not oggs:
        tg_send_text(chat_id, "माफ़ कीजिए, आवाज़ नहीं बन पाई। फिर से /deepvoice भेजिए।")
        return
    used = VOICE_LOG[voice_mark:]
    engines = sorted(set(used)) or ["?"]
    print("deep voice engines", engines, "chunks", len(used), flush=True)
    out = concat_audio(oggs)
    if out and os.path.getsize(out) <= 45 * 1048576:
        try:
            with open(out, "rb") as f:
                tg_call("sendVoice", {"chat_id": chat_id, "caption": caption[:200]},
                        files={"voice": ("deepdive.ogg", f, "audio/ogg")}, timeout=600)
            tg_send_text(chat_id, "आवाज़ तैयार - %s।" % caption)
            return
        except Exception as e:
            print("deep voice send error", repr(e)[:200], flush=True)
    for i, p in enumerate(oggs, 1):
        try:
            with open(p, "rb") as f:
                tg_call("sendVoice", {"chat_id": chat_id, "caption": "%s - हिस्सा %d/%d" % (caption[:120], i, len(oggs))},
                        files={"voice": ("deepdive_%d.ogg" % i, f, "audio/ogg")}, timeout=600)
        except Exception as e:
            print("deep voice part error", repr(e)[:200], flush=True)


def deep_word(chat_id):
    st = DEEP_STATE.get(chat_id)
    if not st or not st.get("text"):
        tg_send_text(chat_id, "पहले डीप डाइव बनवाइए: /deepdive भारतीय संविधान")
        return
    try:
        path = create_docx(st["topic"] + " - डीप डाइव", st["text"])
        name = re.sub(r'[\\/:*?"<>|]', "_", st["topic"])[:50] + " - deep dive.docx"
        tg_send_document(chat_id, path, name)
        tg_send_text(chat_id, "Word फ़ाइल तैयार - %s" % st["topic"])
    except Exception as e:
        print("deep word error", repr(e)[:200], flush=True)
        tg_send_text(chat_id, "Word फ़ाइल नहीं बन पाई। फिर से /deepword भेजिए।")


def maths_text(t):
    """गणित के जवाब को साफ़ कीजिए, पर पंक्तियाँ बनी रहें।"""
    t = re.sub(r"\[[^\]]*\]", " ", t or "")
    t = re.sub(r"[*#`_|<>{}~^\\]", " ", t)
    lines = [re.sub(r"[ \t]+", " ", ln).strip() for ln in t.splitlines()]
    return "\n".join([ln for ln in lines if ln])


WELCOME = """नमस्ते आज़ाद! मैं आपका स्टडी बॉट हूँ।

आप मुझसे कुछ भी पूछ सकते हैं - पढ़ाई, सामान्य ज्ञान, गणित, तर्क, अंग्रेज़ी, या रोज़मर्रा की बातें।

लिखकर भेजिए, या माइक दबाकर आवाज़ में बोलिए। जवाब आवाज़ में सुनने के लिए नीचे "आवाज़ में सुनो" दबाइए।

जो चाहें टाइप कीजिए:
/form - फ़ॉर्म के लिए आपकी जानकारी
/quiz - अभ्यास के 5 सवाल
/notes विषय - नोट्स की Word फ़ाइल
/kitab सवाल - आपकी अपनी किताबों और नोट्स में खोज
/syllabus सवाल - UPSC सिलेबस में है या नहीं
/live सवाल - आज की ताज़ा जानकारी (नौकरी, खबर) वेब से
/jobs - ताज़ा सरकारी भर्तियाँ
/open लिंक - पेज पढ़कर जवाब
/pdf विषय - छोटा PDF
/book विषय 100 - बड़ी किताब
/continue - अधूरी किताब आगे
/login dsssb - पोर्टल में लॉगिन
/otp कोड - लॉगिन का OTP
/pages - पोर्टल के लिंक
/fill 3 - उस लिंक के खाने भरें
फ़ॉर्म भरना है - एक-एक खाने की जानकारी, भरना आप खुद
/video विषय 5 - स्लाइड और आवाज़ वाला वीडियो
/deepdive विषय - पूरा डीप डाइव, भागों में (आवाज़: /deepvoice, Word: /deepword)
/seedha सवाल - सीधी, बिना लपेट बात, दोस्त की तरह
/dil - दिल से बात, अपनेपन के साथ (आवाज़ में भी)
/aawaz 1 - आवाज़ बदलिए (1, 2 या 3)
/samjhao सवाल - कदम-दर-कदम समझाया
/maths सवाल - गणित का सवाल, कदम-दर-कदम हल
/voice - पिछला जवाब आवाज़ में
/help - सारे निर्देश"""

HELP = """कैसे इस्तेमाल करें:

1. सवाल लिखकर भेजिए, या माइक दबाकर बोलिए। हर जवाब पहले लिखकर आएगा, फिर उसी जवाब की आवाज़ आएगी (आवाज़ बनने में थोड़ा समय लगता है)। कोई बटन नहीं है - सब कुछ टाइप करके या बोलकर।
2. फ़ोटो या PDF भेजिए - उसे पढ़कर जवाब दूँगा।
3. "आवाज़ में सुनो" दबाने पर पिछला जवाब आवाज़ में आएगा।
4. "नई बातचीत" दबाने पर पुरानी बात भूल जाऊँगा।
5. Word फ़ाइल चाहिए तो लिखिए - "इसका Word फ़ाइल बनाओ"।
6. /quiz - 5 सवालों का अभ्यास। /ans 1 3 2 4 1 से जवाब जाँचिए।
7. /notes विषय - उस विषय के नोट्स Word फ़ाइल में।
8. /jobs - दिव्यांगजन के लिए ताज़ा सरकारी भर्तियाँ, आधिकारिक लिंक के साथ।
9. /script विषय - YouTube एपिसोड की स्क्रिप्ट।
10. "कल सुबह 8 बजे याद दिलाना" कहिए - उस समय बॉट याद दिलाएगा। /reminders से सूची।
11. /open लिंक - कोई सार्वजनिक पेज खोलकर उसका जवाब हिंदी में। लॉगिन वाले पेज नहीं खोलता।
12. /pdf विषय - छोटा PDF। /book विषय 100 - बड़ी किताब PDF में, भाग-भाग करके। /continue - अधूरी किताब आगे बढ़ाइए।
13. /samjhao सवाल - शिक्षक की तरह कदम-दर-कदम समझाया जाएगा, पूरे शब्दों में, आवाज़ में भी।
13ग. /live सवाल - आज की ताज़ा जानकारी वेब से खोजकर: सरकारी नौकरी, भर्ती की अंतिम तिथि, रिज़ल्ट, करंट अफेयर्स। जवाब के साथ स्रोत का नाम और जाँच की तारीख आती है; कुछ न मिले तो बॉट साफ़ कहता है कि नहीं मिला।
13ख. /syllabus सवाल - UPSC सिविल सेवा (प्रारंभिक और मुख्य) के सिलेबस में यह टॉपिक है या नहीं, किस पेपर में है। /syllabus अकेला - पूरा सिलेबस। /syllabus कवर - किन टॉपिक पर आपकी किताबों में सामग्री है और किन पर नहीं।
13क. /kitab सवाल - आपकी अपनी किताबों और नोट्स (DSSSB, SSC MTS, चारों यूनिवर्सिटी पेपर) में खोजकर बताया जाएगा कि किस किताब और किस पेज या इकाई में है। सामान्य सवालों के जवाब भी पहले इन्हीं किताबों से आते हैं, और अंत में स्रोत लिखा आता है।
18. /maths सवाल - गणित का सवाल। हर कदम अलग पंक्ति में, संख्याएँ अंकों में, गुणा-भाग शब्दों में, और जवाब आवाज़ में भी। /maths अकेला लिखने पर सूची आएगी।
18ग. /seedha सवाल - सीधी बात, दोस्त की तरह: घुमाकर नहीं, हल्की मज़ाक के साथ, पर कोई गाली या अपमान नहीं। पढ़ाई का जवाब फिर भी पूरा सही।
18ट. गाना बनाना - गाना बनाओ लिखिए, फिर गाना कैसा चाहिए वह बताइए। चाहें तो बोल भी लिखिए (बोल: ...)। बॉट गाना बनाकर भेजता है, बनने में कुछ मिनट लग सकते हैं, और भीड़ होने पर वह साफ़ बता देता है।
18च. बोलने का लहजा - लड़की की तरह बात करो लिखने पर बॉट स्त्रीलिंग में बोलती है (मैं बताऊँगी, कर रही हूँ) और आवाज़ भी वैसी ही लेती है। लड़के की तरह बात करो लिखने पर पुल्लिंग में लौट आता है। दिल वाले मोड में लहजा अपने आप स्त्रीलिंग का रहता है।
18घ. /dil - दिल से बात, अपनेपन के साथ: आज दिन कैसा रहा, मन कैसा है, हौसला। जवाब छोटा, गर्म और आवाज़ में भी। /dil बंद से मोड बंद। यह बॉट है, यह कभी नहीं कहेगा कि वह इंसान है या आपसे मिलने आएगा।
18ङ. /aawaz - आवाज़ चुनिए। 1 पुरुष शिक्षक की गहरी आवाज़, 2 महिला शिक्षक की साफ़ आवाज़, 3 नरम जवान आवाज़ (दिल मोड के लिए)। जो आवाज़ चुनेंगे, वही हर आवाज़ वाले जवाब में चलेगी। /aawaz अकेला लिखने पर तीनों की सूची और अभी चालू आवाज़।
18ख. /deepdive विषय - उस विषय का पूरा डीप डाइव: 8 से 10 भाग, हर भाग शीर्षक के साथ, सरल हिंदी में, कुछ भी छोटा नहीं। आपकी किताबों में मिले तो स्रोत भी। /deepvoice - पूरा एक आवाज़ में, /deepvoice 3 - सिर्फ़ तीसरा भाग, /deepword - Word फ़ाइल।
    गणित का सवाल सीधे भी पूछ सकते हैं, जैसे "500 का 20 प्रतिशत कितना है" - बॉट खुद समझ लेगा।
14. बॉट आपका अपना DSSSB आवेदन (पोस्ट 810/26) नहीं छुएगा। पोर्टल का काम सिर्फ़ तब, जब आप कहें।
15. पोर्टल पर लॉगिन और खाने भरना: /login dsssb, फिर /otp 123456, फिर /pages, फिर /fill 3। बॉट हर भरा खाना दिखाता है और पूछता है जमा कर दूँ? - आपके हाँ कहने पर ही जमा करता है। हाँ न कहें तो कुछ जमा नहीं होता, और पुरानी हाँ कभी नहीं चलती।
16. फ़ोटो के साथ कैप्शन में लिखिए: pdf / 50 kb / 200x230 / print - फ़ोटो का PDF, साइज़ या प्रिंट वाला पेज बन जाएगा।
17. /form - किसी भी फ़ॉर्म के लिए आपकी पूरी जानकारी एक-एक लाइन में।
    /form dsssb या /form ssc या /form rrb - उस पोर्टल के कदम और हर कदम पर चाहिए दस्तावेज़।
   असली फ़ॉर्म: बॉट खाने भरता है, पूरी सूची दिखाता है, और पूछता है जमा कर दूँ? आपके हाँ पर ही जमा होता है।

सीधे कमांड:
/start - शुरुआत
/help - यह मदद
/voice - पिछला जवाब आवाज़ में
/maths - गणित का सवाल कदम-दर-कदम
/deepdive विषय - पूरा डीप डाइव भागों में
/deepvoice - डीप डाइव आवाज़ में
/deepword - डीप डाइव Word फ़ाइल में
/seedha - सीधी बात, दोस्त की तरह
/dil - दिल से बात, अपनेपन के साथ
/aawaz - आवाज़ चुनिए (1, 2 या 3)
/new - नई बातचीत
/form - फ़ॉर्म के लिए आपकी जानकारी
/quiz - अभ्यास के 5 सवाल
/ans - क्विज़ के जवाब जाँचें
/notes विषय - नोट्स की Word फ़ाइल
/jobs - ताज़ा सरकारी भर्तियाँ
/open लिंक - पेज पढ़कर जवाब
/pdf विषय - छोटा PDF
/book विषय 100 - बड़ी किताब
/continue - अधूरी किताब आगे
/script विषय - YouTube स्क्रिप्ट
/reminders - सेट किए याद दिलाना"""

REMOVE_KB = {"remove_keyboard": True}
_kb_cleared = set()

_sessions = {}
_last_reply = {}
_tg_seen = OrderedDict()
DIL_STATE = {}
TONE_STATE = {}
TONE_WORDS = {
    "romantic": ("रोमांटिक", "रोमैंटिक", "रोमांटिक मोड", "प्यार से बात", "प्यार से बोल", "दिल से बात",
                 "दिल से बोल", "जान कह", "romantic"),
    "fun": ("मज़ाक मोड", "मजाक मोड", "मज़ेदार मोड", "मजेदार मोड", "मज़ाक", "मजाक", "मज़ेदार", "मजेदार",
            "हंसाओ", "फनी", "fun", "मज़े", "मजे", "टाइम पास"),
    "teach": ("टीचर मोड", "शिक्षक मोड", "पढ़ाओ", "पढ़ाना", "सिखाओ", "टीचर की तरह", "teacher", "पढ़ाने का अंदाज"),
    "normal": ("सामान्य अंदाज", "नॉर्मल", "normal", "पढ़ाई मोड", "बंद करो", "बंद कर दो", "मोड बंद", "अब बंद"),
}
TONE_PROMPT = {
    "romantic": "\n\nअंदाज़: प्यार और अपनेपन से बात कीजिए, जैसे कोई बहुत अपना धीरे से बोलता हो - 'जान' कहकर, नरमी से, दो से चार छोटे वाक्य। इज़्ज़त बनी रहे: शरीर या यौन की कोई बात नहीं, कब्ज़े की बात नहीं, मिलने का वादा नहीं।",
    "fun": "\n\nअंदाज़: हल्का-फुल्का और मज़ेदार - छोटी मज़ाकिया बात या मज़ेदार उदाहरण, पर उसकी कमज़ोरी, शक्ल, परिवार या दिव्यांगता पर मज़ाक कभी नहीं। जवाब छोटा रखिए।",
    "teach": "\n\nअंदाज़: एक अच्छे शिक्षक की तरह - पहले सरल परिभाषा, फिर छोटा उदाहरण, फिर एक-दो ज़रूरी बिंदु। धैर्य से, बिना डाँट। जवाब पूरा पर साफ़ रखिए।",
}


def tone_of(text):
    low = (text or "").lower()
    for name, words in TONE_WORDS.items():
        if any(w in low for w in words):
            return name
    return None
DIL_HISTORY_MAX = 8


def tg_call(method, params=None, files=None, timeout=90):
    if not TG_API:
        return None
    try:
        if files:
            r = requests.post(TG_API + "/" + method, data=params or {}, files=files, timeout=timeout)
        else:
            r = requests.post(TG_API + "/" + method, json=params or {}, timeout=timeout)
        j = r.json()
        if not j.get("ok"):
            print("tg error", method, str(j)[:300], flush=True)
        return j
    except Exception as e:
        print("tg exception", method, repr(e)[:300], flush=True)
        return None


def tg_send_text(chat_id, text, kb=True):
    text = (text or "माफ़ कीजिए, जवाब नहीं बन पाया।").strip()
    chunks = [text[i:i + 3500] for i in range(0, len(text), 3500)] or [text]
    for i, chunk in enumerate(chunks):
        params = {"chat_id": chat_id, "text": chunk, "disable_web_page_preview": True}
        if kb and i == len(chunks) - 1 and chat_id not in _kb_cleared:
            params["reply_markup"] = REMOVE_KB
            _kb_cleared.add(chat_id)
        tg_call("sendMessage", params)


PDF_DEEP = """नीचे एक PDF की सामग्री है। इसे पढ़कर आज़ाद के लिए विस्तृत नोट्स हिंदी में बनाइए - मुख्य बातें, परिभाषाएँ, ज़रूरी तथ्य और परीक्षा में पूछे जाने वाले बिंदु। किसी स्रोत, किताब या वेबसाइट का नाम मत लिखिए। साफ़ छोटे वाक्यों में, तारे और हैश नहीं।

सामग्री:
%s"""

PDF_SCRIPT = """नीचे एक PDF की सामग्री है। इसका ऐसा हिंदी स्क्रिप्ट बनाइए जो सुनने में आसान हो - लगभग 600 शब्द, सीधे वाक्य, कोई तारे, हैश, कोष्ठक या स्रोत का नाम नहीं। पहले बताइए कि फ़ाइल किस बारे में है, फिर मुख्य बातें क्रम से।

सामग्री:
%s"""


def pdf_text(data):
    """PDF से टेक्स्ट निकालिए।"""
    try:
        from pypdf import PdfReader
        r = PdfReader(io.BytesIO(data))
        t = "\n".join((p.extract_text() or "") for p in r.pages)
        return t.strip()
    except Exception as e:
        print("pdf extract error", repr(e)[:150], flush=True)
        return ""


def pdf_work(chat_id, data, name=None):
    """PDF से विस्तृत नोट्स और आवाज़ बनाइए।"""
    txt = pdf_text(data)
    if len(txt) < 200:
        tg_send_text(chat_id, ("यह PDF स्कैन की हुई कॉपी लगती है - इसमें से टेक्स्ट नहीं निकलता, इसलिए नोट्स या आवाज़ नहीं बन सकती।\n\n"
                               "इसके बदले ये काम करेंगे: उसी फ़ाइल का टेक्स्ट वाला PDF भेजिए, या पन्नों की फ़ोटो भेजिए - उन्हें पढ़कर नोट्स और आवाज़ बना दूँगा।"))
        return
    txt = txt[:60000]
    PDF_STATE[chat_id] = {"text": txt, "name": name, "at": time.time()}
    tg_call("sendChatAction", {"chat_id": chat_id, "action": "typing"})
    try:
        notes = ask_gemini(PDF_DEEP % txt, system=TG_SYSTEM, lite=True)
    except Exception as e:
        notes = ""
        print("pdf notes error", repr(e)[:150], flush=True)
    if notes:
        tg_send_text(chat_id, clean_text(notes))
    tg_call("sendChatAction", {"chat_id": chat_id, "action": "record_voice"})
    try:
        script = ask_gemini(PDF_SCRIPT % txt[:30000], system=TG_SYSTEM, lite=True)
    except Exception as e:
        script = ""
        print("pdf script error", repr(e)[:150], flush=True)
    vp = make_voice(script, limit=900) if script else None
    if vp:
        tg_send_voice(chat_id, vp)
    else:
        tg_send_text(chat_id, "आवाज़ नहीं बन पाई - आवाज़ सेवा की सीमा पूरी हो गई है।")
    tg_send_text(chat_id, "इसी PDF का पूरा डीप डाइव चाहिए तो /pdfdeep लिखिए - भागों में बनेगा, कुछ मिनट लगेंगे।")


def tg_download(file_id):
    j = tg_call("getFile", {"file_id": file_id})
    if not j or not j.get("ok"):
        return None
    path = j["result"].get("file_path")
    if not path:
        return None
    try:
        r = requests.get("https://api.telegram.org/file/bot" + TELEGRAM_TOKEN + "/" + path, timeout=120)
        return r.content if r.ok else None
    except Exception as e:
        print("tg download error", repr(e)[:200], flush=True)
        return None


def tg_send_document(chat_id, path, filename):
    try:
        with open(path, "rb") as f:
            tg_call("sendDocument", {"chat_id": chat_id, "caption": filename},
                    files={"document": (filename, f, DOCX_MIME)}, timeout=180)
    except Exception as e:
        print("tg document error", repr(e)[:200], flush=True)


_diag = {}


def _ffmpeg():
    import shutil
    p = shutil.which("ffmpeg")
    if p:
        return p
    import imageio_ffmpeg
    return imageio_ffmpeg.get_ffmpeg_exe()


def gemini_tts_wav(text, voice=None):
    """Gemini TTS -> 24 kHz mono WAV. Returns path or None."""
    url = ("https://generativelanguage.googleapis.com/v1beta/models/" + TTS_MODEL +
           ":generateContent?key=" + GEMINI_KEY)
    names = [voice or TTS_VOICE]
    if names[0] != TTS_VOICE:
        # चुनी हुई आवाज़ का नाम न चले तो सामान्य आवाज़ से बना दीजिए, आवाज़ खाली न रहे।
        names.append(TTS_VOICE)
    part = None
    for name in names:
        body = {
            "contents": [{"parts": [{"text": text}]}],
            "generationConfig": {
                "responseModalities": ["AUDIO"],
                "speechConfig": {"voiceConfig": {"prebuiltVoiceConfig": {"voiceName": name}}},
            },
        }
        try:
            r = requests.post(url, json=body, timeout=120)
        except Exception as e:
            _diag["tts_exc"] = repr(e)[:300]
            print("tts error", repr(e)[:300], flush=True)
            return None
        if r.status_code == 200:
            try:
                part = r.json()["candidates"][0]["content"]["parts"][0]
                break
            except Exception as e:
                _diag["tts_exc"] = repr(e)[:300]
                print("tts parse error", repr(e)[:300], flush=True)
                return None
        _diag["tts_http"] = "%s %s %s" % (name, r.status_code, r.text[:300])
        print("tts http", name, r.status_code, r.text[:300], flush=True)
        if r.status_code != 400:
            return None
    if not part:
        return None
    try:
        inline = part["inlineData"]
        data = base64.b64decode(inline["data"])
        rate = 24000
        m = re.search(r"rate=(\d+)", inline.get("mimeType", ""))
        if m:
            rate = int(m.group(1))
        fd, path = tempfile.mkstemp(suffix=".wav")
        os.close(fd)
        with wave.open(path, "wb") as w:
            w.setnchannels(1)
            w.setsampwidth(2)
            w.setframerate(rate)
            w.writeframes(data)
        return path
    except Exception as e:
        _diag["tts_exc"] = repr(e)[:300]
        print("tts error", repr(e)[:300], flush=True)
        return None


def gtts_mp3(text):
    try:
        from gtts import gTTS
        fd, path = tempfile.mkstemp(suffix=".mp3")
        os.close(fd)
        gTTS(text=text, lang="hi", slow=False).save(path)
        return path
    except Exception as e:
        _diag["gtts_exc"] = repr(e)[:300]
        print("gtts error", repr(e)[:300], flush=True)
        return None


def to_ogg(src):
    try:
        fd, out = tempfile.mkstemp(suffix=".ogg")
        os.close(fd)
        p = subprocess.run([_ffmpeg(), "-y", "-i", src, "-c:a", "libopus",
                            "-b:a", "32k", "-ar", "48000", "-ac", "1", out],
                           capture_output=True, text=True, timeout=180)
        if p.returncode != 0:
            _diag["ffmpeg"] = p.stderr[-300:]
            print("ffmpeg fail", p.stderr[-300:], flush=True)
            return None
        return out
    except Exception as e:
        _diag["ffmpeg_exc"] = repr(e)[:300]
        print("ffmpeg error", repr(e)[:300], flush=True)
        return None


VOICE_LOG = []


def make_voice(text, limit=700, engine=None, gemini_retries=0, voice=None):
    """आवाज़ बनाइए। engine="gemini" तो सिर्फ़ Gemini की अच्छी आवाज़ (कुछ देर दोबारा कोशिश),
    engine="gtts" तो सिर्फ़ gTTS; None तो पहले Gemini, न बने तो gTTS।"""
    clean = re.sub(r"\[[^\]]*\]", " ", text or "")
    clean = re.sub(r"[*#`_|<>{}~^\\]", " ", clean)
    clean = re.sub(r"https?://\S+", " ", clean)
    clean = re.sub(r"\s+", " ", clean).strip()[:limit]
    if not clean:
        return None
    src = None
    used = "gtts"
    if engine in (None, "gemini"):
        for attempt in range(gemini_retries + 1):
            src = gemini_tts_wav(clean, voice or picked_voice())
            if src:
                used = "gemini"
                break
            if attempt < gemini_retries:
                time.sleep(8)
    if not src and engine in (None, "gtts"):
        src = gtts_mp3(clean)
        used = "gtts"
    if not src:
        return None
    out = to_ogg(src)
    if out:
        VOICE_LOG.append(used)
        del VOICE_LOG[:-60]
    return out


def tg_send_voice(chat_id, ogg_path):
    try:
        with open(ogg_path, "rb") as f:
            tg_call("sendVoice", {"chat_id": chat_id, "caption": ""},
                    files={"voice": ("jawab.ogg", f, "audio/ogg")}, timeout=180)
    except Exception as e:
        print("tg voice error", repr(e)[:200], flush=True)


# ---------------- दिल मोड (warm companion) ----------------
def dil_state(chat_id):
    st = DIL_STATE.get(chat_id)
    if not st:
        st = {"on": False, "history": [], "day": {"date": "", "notes": []}}
        DIL_STATE[chat_id] = st
    if "day" not in st:
        st["day"] = {"date": "", "notes": []}
    return st


def dil_reply(chat_id, text):
    """दिल मोड का एक जवाब: पहले पाठ, फिर उसी जवाब की आवाज़।"""
    st = dil_state(chat_id)
    tg_call("sendChatAction", {"chat_id": chat_id, "action": "typing"})
    try:
        today = _ist_now().strftime("%d-%m-%Y")
        if st.get("day", {}).get("date") != today:
            st["day"] = {"date": today, "notes": []}
        def _dil_ask(p, hist=None, **kw):
            sys_p = kw.pop("system", "") or ""
            return ask_gemini(p, hist, system=sys_p + gender_prompt(chat_id), **kw)
        body = dil.answer(text, st["history"], ask=_dil_ask, notes=st["day"].get("notes"))
    except Exception as e:
        print("dil error", repr(e)[:200], flush=True)
        body = ""
    if not body:
        tg_send_text(chat_id, "अभी जवाब नहीं बन पाया। थोड़ी देर बाद फिर बोलिए।")
        return
    tg_send_text(chat_id, body)
    tg_call("sendChatAction", {"chat_id": chat_id, "action": "record_voice"})
    vp = make_voice(body, limit=900, voice=VOICE_DIL)
    if vp:
        tg_send_voice(chat_id, vp)
    note = re.sub(r"\s+", " ", (text or "").strip())[:110]
    if note:
        ns = st["day"].setdefault("notes", [])
        ns.append(note)
        del ns[:-8]
    with _lock:
        st["history"].append({"role": "user", "text": text[:1000]})
        st["history"].append({"role": "model", "text": body[:2000]})
        del st["history"][:-2 * DIL_HISTORY_MAX]
        _last_reply[chat_id] = body


# ---------------- गाना बनाना (ACE-Step v1.5, Hugging Face Space) ----------------
HF_TOKEN = (os.environ.get("HF_TOKEN") or _secret_file("hf_token")).strip()
ACE_SPACE = "ACE-Music/Ace-Step-v1.5"
ACE_INFO_URL = "https://ace-music-ace-step-v1-5.hf.space/gradio_api/info"
ACE_PARAMS = {"v": None}
_song_lock = threading.Lock()
SONG_MODE = {}


def _ace_params():
    if ACE_PARAMS["v"]:
        return ACE_PARAMS["v"]
    r = requests.get(ACE_INFO_URL, timeout=30)
    d = r.json()
    ps = d["named_endpoints"]["/generation_wrapper"]["parameters"]
    ACE_PARAMS["v"] = [(p.get("parameter_name"), p.get("parameter_default")) for p in ps]
    return ACE_PARAMS["v"]


def _song_vals(desc, lyrics=None):
    ps = _ace_params()
    names = [n for n, _ in ps]
    vals = [v for _, v in ps]
    def setv(k, v):
        if k in names:
            vals[names.index(k)] = v
    if lyrics:
        setv("generation_mode", "custom")
        setv("param_4", desc)
        setv("param_5", lyrics)
        setv("param_9", "hi")
    else:
        setv("generation_mode", "simple")
        setv("simple_query_input", desc)
        setv("simple_vocal_language", "hi")
    setv("param_16", 1)
    setv("param_10", 8)
    setv("param_30", "mp3")
    setv("param_32", False)
    return vals


def _song_err_msg(e):
    t = (str(e) or "")[:400].lower()
    if "quota" in t:
        return "आज की मुफ़्त सीमा खत्म हो गई, इसलिए गाना अभी नहीं बन सकता। कल फिर भेजिए।"
    if "queue" in t or "busy" in t or "waiting" in t:
        return "अभी बहुत भीड़ है, गाना नहीं बन पाया। थोड़ी देर बाद फिर भेजिए।"
    if "not initialized" in t:
        return "गाना बनाने वाली सेवा अभी तैयार नहीं हुई। थोड़ी देर बाद फिर भेजिए।"
    if "timeout" in t or "timed out" in t:
        return "गाना बनाने में बहुत समय लग रहा है, इसलिए रोक दिया। थोड़ी देर बाद फिर भेजिए।"
    return "गाना नहीं बन पाया। थोड़ी देर बाद फिर भेजिए।"


def _song_send(chat_id, desc, lyrics=None):
    if not HF_TOKEN:
        tg_send_text(chat_id, "गाना बनाने का सेटअप अभी बाकी है। तैयार होते ही बता दूँगा।")
        return
    if not _song_lock.acquire(blocking=False):
        tg_send_text(chat_id, "एक गाना पहले से बन रहा है। उसके खत्म होने का इंतज़ार कीजिए।")
        return
    tg_send_text(chat_id, "गाना बनाना शुरू किया। कुछ मिनट लग सकते हैं - तैयार होते ही भेज दूँगा।")

    def work():
        try:
            from gradio_client import Client
            vals = _song_vals(desc, lyrics)
            os.environ["HF_TOKEN"] = HF_TOKEN
            try:
                c = Client(ACE_SPACE, token=HF_TOKEN, verbose=False)
            except TypeError:
                c = Client(ACE_SPACE, verbose=False)
            res = c.predict(*vals, api_name="/generation_wrapper")
            path = ""
            for v in res or []:
                if isinstance(v, str) and v.lower().endswith((".mp3", ".wav", ".flac", ".ogg")):
                    path = v
                    break
            if not path:
                for v in res or []:
                    if isinstance(v, dict) and str(v.get("path", "")).lower().endswith((".mp3", ".wav", ".flac", ".ogg")):
                        path = v.get("path")
                        break
            if path and os.path.exists(path):
                tg_send_document(chat_id, path, "gaana.mp3")
                tg_send_text(chat_id, "गाना तैयार है - ऊपर भेज दिया।")
            else:
                tg_send_text(chat_id, "गाना बना पर फ़ाइल नहीं मिली। फिर से भेजिए।")
        except Exception as e:
            print("song error", repr(e)[:300], flush=True)
            tg_send_text(chat_id, _song_err_msg(e))
        finally:
            try:
                _song_lock.release()
            except Exception:
                pass

    threading.Thread(target=work, daemon=True).start()


def song_route(chat_id, text):
    t = (text or "").strip()
    if not t:
        return False
    low = t.lower()
    if SONG_MODE.get(chat_id) and not t.startswith("/"):
        SONG_MODE.pop(chat_id, None)
        desc, lyr = t, None
        for mark in ("बोल:", "बोल -", "lyrics:"):
            if mark in t:
                parts = t.split(mark, 1)
                desc, lyr = parts[0].strip(), parts[1].strip()
                break
        _song_send(chat_id, desc or "एक सुंदर हिंदी गीत", lyr)
        return True
    trig = None
    for w in ("गाना बनाओ", "गाना बनाओगे", "गीत बनाओ", "गाना चाहिए", "song बनाओ", "make a song", "song banao"):
        if w in low:
            trig = w
            break
    if not trig:
        return False
    rest = t
    idx = rest.lower().find(trig)
    if idx >= 0:
        rest = rest[:idx] + rest[idx + len(trig):]
    rest = rest.strip(" :,-")
    if not rest:
        SONG_MODE[chat_id] = True
        msg = ("ठीक है। गाना कैसा चाहिए, लिखिए - जैसे कोई भाव, मौसम, या कहानी। चाहें तो बोल भी लिखिए, जैसे: बोल: पहली पंक्ति ...। "
               "फिर मैं गाना बनाकर भेज दूँगा।")
        tg_send_text(chat_id, msg)
        tg_call("sendChatAction", {"chat_id": chat_id, "action": "record_voice"})
        vp = make_voice(msg, limit=300)
        if vp:
            tg_send_voice(chat_id, vp)
        return True
    desc, lyr = rest, None
    for mark in ("बोल:", "बोल -", "lyrics:"):
        if mark in rest:
            parts = rest.split(mark, 1)
            desc, lyr = parts[0].strip(), parts[1].strip()
            break
    _song_send(chat_id, desc or "एक सुंदर हिंदी गीत", lyr)
    return True


# ---------------- बोलने का लहजा (लड़का / लड़की) ----------------
GENDER_FILE = "/tmp/gender_choice.json"
GENDER = {}
_gender_lock = threading.Lock()

GENDER_F_PROMPT = "\n\nबोलने का ढंग: आप स्त्रीलिंग में बोलिए - जैसे मैं बताऊँगी, मैं कर रही हूँ, मुझे लगी, मैं समझ गई, मैं तैयार हूँ। पुल्लिंग रूप (बताऊँगा, कर रहा हूँ, समझ गया) मत लिखिए। बात वही रहे, सिर्फ़ लहजा स्त्रीलिंग का हो।"


def _gender_load():
    global GENDER
    try:
        with open(GENDER_FILE) as f:
            d = json.load(f)
        if isinstance(d, dict):
            GENDER = {str(k): v for k, v in d.items() if v in ("f", "m")}
    except Exception:
        GENDER = {}


def _gender_save():
    try:
        with open(GENDER_FILE, "w") as f:
            json.dump(GENDER, f)
    except Exception as e:
        print("gender save error", repr(e)[:150], flush=True)


def gender_of(chat_id):
    g = GENDER.get(str(chat_id))
    if g:
        return g
    try:
        if dil_state(chat_id)["on"]:
            return "f"
    except Exception:
        pass
    return ""


def gender_prompt(chat_id):
    if gender_of(chat_id) == "f":
        return GENDER_F_PROMPT
    return ""


_gender_load()


# ---------------- आवाज़ चुनना (/aawaz) ----------------
# तीन साफ़ अलग आवाज़ें: पुरुष शिक्षक, महिला शिक्षक, और दिल मोड के लिए नरम-जवान आवाज़।
VOICE_OPTIONS = [
    ("1", "Charon", "पुरुष शिक्षक की गहरी, गंभीर आवाज़"),
    ("2", "Kore", "महिला शिक्षक की साफ़, स्थिर आवाज़"),
    ("3", "Leda", "नरम, जवान आवाज़ - दिल मोड के लिए"),
]
VOICE_DEFAULT = "Kore"
VOICE_DIL = "Leda"
VOICE_FILE = "/tmp/voice_choice.json"
VOICE_PICK = {}
_voice_lock = threading.Lock()
_VOICE_CHAT = contextvars.ContextVar("voice_chat", default=None)


def _voice_load():
    global VOICE_PICK
    try:
        with open(VOICE_FILE) as f:
            data = json.load(f)
        if isinstance(data, dict):
            VOICE_PICK = {str(k): str(v) for k, v in data.items() if str(v) in ("1", "2", "3")}
    except Exception:
        VOICE_PICK = {}


def _voice_save():
    try:
        with open(VOICE_FILE, "w") as f:
            json.dump(VOICE_PICK, f)
    except Exception as e:
        print("voice save error", repr(e)[:150], flush=True)


def voice_name(pick):
    for key, name, _lbl in VOICE_OPTIONS:
        if key == pick:
            return name
    return VOICE_DEFAULT


def voice_label(pick):
    for key, _name, lbl in VOICE_OPTIONS:
        if key == pick:
            return lbl
    return ""


def picked_voice(chat_id=None):
    """किस आवाज़ में बोलना है: उसकी चुनी हुई, वरना दिल मोड में नरम आवाज़, वरना सामान्य।"""
    if chat_id is None:
        chat_id = _VOICE_CHAT.get()
    if chat_id is not None:
        pick = VOICE_PICK.get(str(chat_id))
        _fem = (gender_of(chat_id) == "f")
        if pick:
            _nm = voice_name(pick)
            if _fem and _nm == "Charon":
                return "Kore"
            return _nm
        try:
            if dil_state(chat_id)["on"]:
                return VOICE_DIL
        except Exception:
            pass
        if _fem:
            return "Kore"
    return VOICE_DEFAULT


_voice_load()


QUIZ_STATE = {}

QUIZ_PROMPT = """DSSSB MTS परीक्षा की तैयारी के लिए 5 बहुविकल्पीय प्रश्न हिंदी में बनाइए।
विषय: %s
हर प्रश्न बहुत छोटा रखें, चार विकल्प छोटे शब्दों में।
सिर्फ़ JSON दीजिए, कुछ और नहीं:
{"questions":[{"q":"प्रश्न","options":["विकल्प1","विकल्प2","विकल्प3","विकल्प4"],"answer":2,"why":"एक छोटी पंक्ति में कारण"}]}
answer में सही विकल्प का नंबर 1 से 4 तक।"""

NOTES_PROMPT = """विषय: %s
इस विषय पर DSSSB MTS परीक्षा के लिए छोटे, साफ़ नोट्स हिंदी में बनाइए।
पहली पंक्ति में सिर्फ़ [DOCX: शीर्षक] लिखें, फिर नीचे नोट्स दें।
नोट्स में मुख्य बातें, आसान भाषा, छोटे वाक्य, कोई तारा या हैश नहीं।"""


def json_gemini(prompt, system=None):
    last = None
    for model in _model_order():
        try:
            resp = client.models.generate_content(
                model=model,
                contents=prompt,
                config=types.GenerateContentConfig(
                    system_instruction=system or TG_SYSTEM,
                    response_mime_type="application/json"),
            )
            _model_ok["name"] = model
            return json.loads(resp.text or "{}")
        except Exception as e:
            last = e
            print("json_gemini fallback:", model, repr(e)[:160], flush=True)
            continue
    raise last


def quiz_text(items):
    lines = ["क्विज़ - 5 प्रश्न", ""]
    for i, it in enumerate(items, 1):
        lines.append("%d. %s" % (i, it.get("q", "")))
        for j, opt in enumerate(it.get("options", [])[:4], 1):
            lines.append("   %d) %s" % (j, opt))
        lines.append("")
    lines.append("जवाब भेजिए ऐसे: /ans 1 3 2 4 1")
    lines.append("यानी क्रम से हर प्रश्न का विकल्प नंबर।")
    lines.append("सीधे जवाब देखने हैं तो सिर्फ़ /ans भेजिए।")
    return "\n".join(lines)


def grade_text(items, picks):
    if not picks:
        return "जवाब: " + ", ".join("%d - विकल्प %s" % (i, it.get("answer")) for i, it in enumerate(items, 1))
    right = 0
    out = []
    for i, it in enumerate(items, 1):
        ans = it.get("answer")
        if i <= len(picks):
            if picks[i - 1] == ans:
                right += 1
                out.append("%d - सही" % i)
            else:
                out.append("%d - गलत, सही जवाब %s. %s" % (i, ans, it.get("why", "")))
        else:
            out.append("%d - छोड़ा, सही जवाब %s" % (i, ans))
    head = "आपके %d में से %d सही।" % (len(items), right)
    return head + "\n" + "\n".join(out)



# ---------------- reminders ----------------
REM_FILE = "/tmp/reminders.json"
_reminders = []
_rem_lock = threading.Lock()

REM_PROMPT = """अभी का समय: %s (भारत, Asia/Kolkata)।
उपयोगकर्ता का संदेश: "%s"

अगर संदेश में किसी काम के लिए याद दिलाने का अनुरोध है, तो याद दिलाने का सही समय निकालिए और सिर्फ़ JSON दीजिए:
{"when":"YYYY-MM-DDTHH:MM:SS+05:30","text":"क्या याद दिलाना है, छोटा वाक्य"}
अगर समय साफ़ नहीं है या याद दिलाने का अनुरोध नहीं है, तो यह दीजिए: {"when":"","text":""}"""

JOBS_PROMPT = """आज %s है।
10वीं या 12वीं पास के लिए भारत में सरकारी नौकरी की ताज़ा भर्तियाँ खोजिए, खासकर दिव्यांगजन (दृष्टिबाधित) के लिए आरक्षित पद।
हर भर्ती के लिए सिर्फ़ ये पंक्तियाँ: विभाग, पद, योग्यता, अंतिम तिथि, आधिकारिक लिंक।
पक्की पुष्टि न हो तो उस भर्ती को छोड़ दीजिए। ज़्यादा से ज़्यादा 5 भर्तियाँ। सरल हिंदी, छोटी पंक्तियाँ, कोई तारा नहीं।"""

SCRIPT_PROMPT = """YouTube चैनल के लिए सामान्य ज्ञान (GA) सीरीज़ का एक एपिसोड लिखिए।
विषय: %s
ढाँचा: पहली पंक्ति में सिर्फ़ [DOCX: स्क्रिप्ट शीर्षक] लिखें, फिर नीचे:
1. हुक - पहले 15 सेकंड
2. मुख्य बातें - 5 से 7 छोटे बिंदु, हर बिंदु दो वाक्य
3. सवाल-जवाब वाला अंत - दर्शकों से एक सवाल
4. अगले एपिसोड का संकेत
भाषा सरल हिंदी, बोलने लायक, छोटे वाक्य। कोई तारा या हैश नहीं।"""


def _rem_load():
    global _reminders
    try:
        with open(REM_FILE) as f:
            data = json.load(f)
        if isinstance(data, list):
            _reminders = [r for r in data if isinstance(r, dict) and r.get("when")]
    except Exception:
        _reminders = []


def _rem_save():
    try:
        with open(REM_FILE, "w") as f:
            json.dump(_reminders, f, ensure_ascii=False)
    except Exception as e:
        print("rem save error", repr(e)[:150], flush=True)


def _rem_loop():
    while True:
        time.sleep(15)
        try:
            now = time.time()
            due = []
            with _rem_lock:
                for r in list(_reminders):
                    if float(r.get("when", 0)) <= now:
                        due.append(r)
                        _reminders.remove(r)
                if due:
                    _rem_save()
            for r in due:
                chat_id = r.get("chat_id")
                if not chat_id:
                    continue
                _VOICE_CHAT.set(chat_id)
                msg = "याद दिलाना: " + str(r.get("text", ""))
                tg_send_text(chat_id, msg)
                tg_call("sendChatAction", {"chat_id": chat_id, "action": "record_voice"})
                vp = make_voice(msg)
                if vp:
                    tg_send_voice(chat_id, vp)
        except Exception as e:
            print("rem loop error", repr(e)[:200], flush=True)


def ist_now():
    return time.strftime("%Y-%m-%d %H:%M:%S", time.localtime())


def parse_reminder(text):
    try:
        data = json_gemini(REM_PROMPT % (ist_now(), text))
    except Exception as e:
        print("rem parse error", repr(e)[:200], flush=True)
        return None
    when = (data.get("when") or "").strip()
    what = (data.get("text") or "").strip()
    if not when or not what:
        return None
    try:
        ts = datetime.datetime.fromisoformat(when).timestamp()
    except Exception:
        return None
    if ts <= time.time() + 30:
        return None
    return {"when": ts, "text": what}


JOBS_SOURCES = ("https://www.freejobalert.com/", "https://www.sarkariresult.com/")

JOBS_SUM = """आज %s है। नीचे एक सरकारी नौकरी वाली वेबसाइट का पाठ है (स्रोत: %s)।
इसमें से ऐसी भर्तियाँ चुनिए जो 10वीं या 12वीं पास के लिए हों, और जिनमें दिव्यांगजन (PwBD) के पद हों या आम भर्ती हों।
हर भर्ती के लिए दो या तीन छोटी पंक्तियाँ: नाम और विभाग, योग्यता, अंतिम तिथि।
ज़्यादा से ज़्यादा 5 भर्तियाँ। जो पक्का न हो उसे छोड़ दीजिए। सरल हिंदी, कोई तारा या हैश नहीं।
अंत में एक छोटी पंक्ति: आवेदन और पूरी जानकारी के लिए स्रोत साइट देखिए।

पाठ:
%s"""


def _page_text(url, limit=9000):
    try:
        r = requests.get(url, timeout=25, headers={"User-Agent": "Mozilla/5.0 (Linux; Android 12)"})
        if not r.ok:
            return ""
        h = r.text
        h = re.sub(r"<script.*?</script>|<style.*?</style>", " ", h, flags=re.S | re.I)
        h = re.sub(r"<[^>]+>", " ", h)
        h = re.sub(r"&#?\w+;", " ", h)
        h = re.sub(r"\s+", " ", h)
        return h[:limit]
    except Exception as e:
        print("page fetch error", url, repr(e)[:150], flush=True)
        return ""


def jobs_answer():
    for url in JOBS_SOURCES:
        txt = _page_text(url)
        if len(txt) > 1500:
            try:
                ans = ask_gemini(JOBS_SUM % (ist_now(), url, txt), system=TG_SYSTEM)
            except Exception as e:
                print("jobs summarize error", repr(e)[:200], flush=True)
                ans = ""
            if ans and ans.strip():
                return ans.strip() + "\n\nस्रोत: " + url
    return ""


PORTAL_STEPS = {}

PORTAL_STEPS["dsssb"] = """DSSSB फ़ॉर्म - कदम और दस्तावेज़

1. नया पंजीकरण - मोबाइल नंबर और ईमेल, OTP आएगा
2. व्यक्तिगत जानकारी - आधार कार्ड (नाम, जन्म तिथि, पिता और माता का नाम)
3. वर्ग - जाति प्रमाण पत्र (SC)
4. पता - आधार कार्ड वाला पता
5. शिक्षा - 10वीं मार्कशीट, 12वीं मार्कशीट
6. दिव्यांगता - यूडीआईडी कार्ड (100 प्रतिशत दृष्टिबाधित)
7. फोटो - पासपोर्ट साइज़ रंगीन फोटो
8. हस्ताक्षर - बाएँ अंगूठे का निशान, स्कैन या साफ़ फोटो
9. लाइव फोटो - फॉर्म भरते समय कैमरा खुलेगा
10. अंतिम जाँच - सारी जानकारी मिलाकर देखिए, फिर शुल्क और सबमिट"""

PORTAL_STEPS["ssc"] = """SSC फ़ॉर्म - कदम और दस्तावेज़

1. एक बार पंजीकरण (OTR) - आधार, मोबाइल, ईमेल, OTP
2. आवेदन - व्यक्तिगत जानकारी आधार के हिसाब से
3. शिक्षा - 10वीं और 12वीं की मार्कशीट
4. वर्ग - जाति प्रमाण पत्र (SC)
5. दिव्यांगता - यूडीआईडी कार्ड
6. फोटो और हस्ताक्षर - आकार साइट पर लिखा होता है, वही मानिए
7. शुल्क - SC और दिव्यांगजन को छूट हो सकती है, साइट पर देखिए
8. अंतिम जाँच - फिर सबमिट"""

PORTAL_STEPS["rrb"] = """RRB रेलवे फ़ॉर्म - कदम और दस्तावेज़

1. पंजीकरण - मोबाइल, ईमेल, आधार, OTP
2. व्यक्तिगत जानकारी - आधार कार्ड
3. शिक्षा - 10वीं, 12वीं या आई.टी.आई. की मार्कशीट
4. वर्ग - जाति प्रमाण पत्र (SC)
5. दिव्यांगता - यूडीआईडी कार्ड
6. फोटो, हस्ताक्षर और बाएँ अंगूठे का निशान - रेलवे अंगूठे का निशान अलग से माँगता है
7. शुल्क - SC, दिव्यांगजन और महिलाओं को छूट हो सकती है, साइट पर देखिए
8. अंतिम जाँच - फिर सबमिट"""

PORTAL_ALIASES = {
    "dsssb": "dsssb", "delhi": "dsssb", "mts": "dsssb",
    "ssc": "ssc", "cgl": "ssc", "chsl": "ssc", "gd": "ssc",
    "rrb": "rrb", "railway": "rrb", "rail": "rrb", "ntpc": "rrb",
}

PORTAL_TAIL = """

अंतिम तिथि याद दिलाने के लिए ऐसे लिखिए:
20 दिसंबर सुबह 9 बजे याद दिलाना DSSSB फॉर्म भरना है
पूरी जानकारी सूची के लिए /form भेजिए।"""



_BROWSER_LOCK = threading.Lock()

OPEN_PROMPT = """नीचे एक वेब पेज का पाठ है।
शीर्षक: %s
लिंक: %s
उपयोगकर्ता का सवाल: %s

सरल हिंदी में जवाब दीजिए - जितना ज़रूरी हो उतना, छोटे वाक्यों में। सवाल पूछा है तो उसी का सीधा जवाब दीजिए। तारीखें, रकम और आवेदन की बातें ज़रूर बताइए। किसी वेबसाइट या लिंक का नाम मत लिखिए। कोई तारा या हैश नहीं।

पाठ:
%s"""


def _browser_read(url):
    from playwright.sync_api import sync_playwright
    with sync_playwright() as p:
        b = p.chromium.launch(headless=True, args=["--no-sandbox", "--disable-dev-shm-usage",
                                                   "--disable-gpu", "--no-zygote", "--single-process"])
        try:
            pg = b.new_page()
            pg.goto(url, timeout=45000, wait_until="domcontentloaded")
            title = pg.title()
            if pg.query_selector("input[type=password]"):
                return {"login": True, "title": title, "url": pg.url, "text": ""}
            try:
                pg.wait_for_timeout(1500)
            except Exception:
                pass
            text = (pg.inner_text("body") or "")[:12000]
            return {"login": False, "title": title, "url": pg.url, "text": text}
        finally:
            try:
                b.close()
            except Exception:
                pass


# ---------------- फ़ॉर्म भरने में मदद (सिर्फ़ जानकारी, भरना आप खुद) ----------------
FORM_VALUES_FILE = "/tmp/form_values.json"
_form_lock = threading.Lock()
_form_mode = {}
_form_values = {}

FORM_FIELDS = [
    ("name", "नाम", ["नाम", "name", "पूरा नाम", "full name"]),
    ("father", "पिता का नाम", ["पिता", "पिता का नाम", "father", "pita"]),
    ("mother", "माता का नाम", ["माता", "माँ", "माता का नाम", "mother", "mata"]),
    ("dob", "जन्म तिथि", ["जन्म तिथि", "जन्म", "dob", "birth", "date of birth"]),
    ("gender", "लिंग", ["लिंग", "gender"]),
    ("marital", "वैवाहिक स्थिति", ["वैवाहिक", "शादी", "marital"]),
    ("category", "वर्ग", ["वर्ग", "श्रेणी", "जाति", "category", "caste"]),
    ("disability", "दिव्यांगता", ["दिव्यांगता", "दिव्यांग", "विकलांगता", "disability"]),
    ("udid", "यूडीआईडी नंबर", ["यूडीआईडी", "यूडीआई", "udid"]),
    ("aadhaar", "आधार नंबर", ["आधार", "आधार नंबर", "aadhaar", "adhar"]),
    ("address", "पता", ["पता", "पूरा पता", "address"]),
    ("district", "जिला", ["जिला", "district"]),
    ("state", "राज्य", ["राज्य", "state"]),
    ("pin", "पिन कोड", ["पिन", "पिन कोड", "pincode"]),
    ("mobile", "मोबाइल नंबर", ["मोबाइल", "मोबाइल नंबर", "फोन", "phone", "mobile"]),
    ("email", "ईमेल", ["ईमेल", "email", "mail"]),
    ("tenth", "10वीं", ["10वीं", "दसवीं", "हाई स्कूल", "tenth"]),
    ("twelfth", "12वीं", ["12वीं", "बारहवीं", "इंटरमीडिएट", "twelfth"]),
    ("graduation", "स्नातक", ["स्नातक", "ग्रेजुएशन", "graduation"]),
    ("bank", "बैंक खाता संख्या", ["बैंक", "बैंक खाता", "खाता संख्या", "account", "bank"]),
    ("ifsc", "आईएफएससी कोड", ["ifsc", "आईएफएससी"]),
    ("photo", "फोटो", ["फोटो", "photo"]),
    ("sign", "हस्ताक्षर", ["हस्ताक्षर", "signature", "अंगूठा"]),
]

FORM_SECRET = ("aadhaar", "udid", "bank", "ifsc")

FORM_DEFAULTS = {
    "name": "आज़ाद कुमार, अंग्रेज़ी में Azad Kumar",
    "father": "अजय कुमार",
    "mother": "शारदा देवी",
    "dob": "10-08-2004, फ़ॉर्म में 10/08/2004",
    "gender": "पुरुष",
    "marital": "अविवाहित",
    "category": "अनुसूचित जाति, SC",
    "disability": "दृष्टिबाधित, 100 प्रतिशत, स्थायी",
    "udid": "UP2210220020003207",
    "aadhaar": "897098290635",
    "address": "गाँव सिंघाहर, पोस्ट अलीपुर, गोला गोकरन नाथ, ज़िला खीरी, उत्तर प्रदेश, पिन 262802",
    "district": "खीरी, लखीमपुर खीरी",
    "state": "उत्तर प्रदेश",
    "pin": "262802",
    "mobile": "8840808108",
    "email": "azkumar4444@gmail.com",
    "tenth": "10वीं पास 2022, 81.50 प्रतिशत",
    "twelfth": "",
    "graduation": "",
    "bank": "",
    "ifsc": "",
    "photo": "पासपोर्ट साइज़ रंगीन फोटो",
    "sign": "बाएँ अंगूठे का निशान, दायाँ अंगूठा भी रखा है",
}

FORM_ORDER = ["name", "father", "mother", "dob", "gender", "marital", "category", "disability",
              "udid", "aadhaar", "address", "district", "state", "pin", "mobile", "email",
              "tenth", "twelfth", "graduation", "bank", "ifsc", "photo", "sign"]


def _form_load():
    global _form_values
    try:
        with open(FORM_VALUES_FILE) as f:
            d = json.load(f)
        if isinstance(d, dict):
            _form_values = {str(k): v for k, v in d.items() if isinstance(v, dict)}
    except Exception:
        _form_values = {}


def _form_save():
    try:
        with open(FORM_VALUES_FILE, "w") as f:
            json.dump(_form_values, f, ensure_ascii=False)
    except Exception as e:
        print("form save error", repr(e)[:150], flush=True)


def _form_data(chat_id):
    d = dict(FORM_DEFAULTS)
    d.update(_form_values.get(str(chat_id)) or {})
    return d


def _form_label(key):
    for k, lab, _al in FORM_FIELDS:
        if k == key:
            return lab
    return key


def _form_match(text):
    t = (text or "").strip().lower()
    for junk in ("बताइए", "बताओ", "क्या है", "क्या हैं", "कितना है", "क्या था", "?", "।", ",", "."):
        t = t.replace(junk, "")
    t = t.strip(" :-")
    if not t or len(t) > 30:
        return None
    for key, lab, aliases in FORM_FIELDS:
        if t == lab.lower():
            return key
        for al in aliases:
            if t == al.lower():
                return key
    return None


def _form_say(chat_id, key, val):
    lab = _form_label(key)
    body = lab + " - " + val
    if key in FORM_SECRET:
        body = body + "\n\nयह जानकारी आवाज़ में नहीं भेज रहा। स्क्रीन पढ़ने वाले से पढ़वा लीजिए।"
    tg_send_text(chat_id, body)
    if key not in FORM_SECRET:
        tg_call("sendChatAction", {"chat_id": chat_id, "action": "record_voice"})
        vp = make_voice(body, limit=400)
        if vp:
            tg_send_voice(chat_id, vp)
    return True


def form_help():
    return ("फ़ॉर्म भरने के लिए आपकी जानकारी मेरे पास सेव है।\n\n"
            "जो चाहिए उसका नाम लिखिए - जैसे आधार नंबर, जन्म तिथि, पता, पिता का नाम। मैं सिर्फ़ वही कीमत भेजूँगा, आप उसे फ़ॉर्म के खाने में टाइप कर लीजिए।\n\n"
            "पूरी सूची देखनी हो तो सूची लिखिए। नई जानकारी जोड़नी या सुधारनी हो तो सेट लिखिए। फ़ॉर्म भरना शुरू करने के लिए फ़ॉर्म भरना है लिखिए।\n\n"
            "साफ़ बात - मैं किसी सरकारी साइट पर फ़ॉर्म नहीं भरता और कुछ जमा नहीं करता। भरना और जमा करना आप खुद करेंगे, मैं सिर्फ़ जानकारी बताता हूँ।")


def form_list(chat_id):
    d = _form_data(chat_id)
    saved, missing = [], []
    for key, lab, _al in FORM_FIELDS:
        if d.get(key):
            saved.append(lab)
        else:
            missing.append(lab)
    lines = ["फ़ॉर्म के लिए सेव जानकारी:"]
    if saved:
        lines.append("सेव है - " + ", ".join(saved))
    if missing:
        lines.append("अभी नहीं है - " + ", ".join(missing))
    lines.append("")
    lines.append("जो चाहिए उसका नाम लिखिए, मैं कीमत भेज दूँगा।")
    tg_send_text(chat_id, "\n".join(lines))
    msg = "आपकी जानकारी सेव है। जो चाहिए उसका नाम लिखिए।"
    if missing:
        msg = msg + " कुछ जानकारी अभी नहीं है, सूची में लिखा है।"
    tg_call("sendChatAction", {"chat_id": chat_id, "action": "record_voice"})
    vp = make_voice(msg, limit=300)
    if vp:
        tg_send_voice(chat_id, vp)


def form_backup(chat_id):
    d = _form_data(chat_id)
    lines = ["आपकी फ़ॉर्म जानकारी, पूरी:"]
    for key, lab, _al in FORM_FIELDS:
        v = d.get(key)
        if v:
            lines.append(lab + " - " + v)
    lines.append("")
    lines.append("यह संदेश अपने पास सेव रखिए।")
    tg_send_text(chat_id, "\n".join(lines))


def _form_ask_next(chat_id):
    st = _form_mode.get(chat_id) or {}
    i = st.get("i", 0)
    if i >= len(FORM_ORDER):
        _form_mode.pop(chat_id, None)
        tg_send_text(chat_id, "सारी जानकारी सेव हो गई। अब जो चाहिए उसका नाम लिखिए।")
        return
    key = FORM_ORDER[i]
    lab = _form_label(key)
    cur = _form_data(chat_id).get(key)
    msg = lab + " बताइए।"
    if cur:
        msg = msg + " अभी सेव है - " + cur + "। बदलना नहीं है तो छोड़ो लिखिए।"
    else:
        msg = msg + " छोड़ना हो तो छोड़ो लिखिए।"
    tg_send_text(chat_id, msg)
    tg_call("sendChatAction", {"chat_id": chat_id, "action": "record_voice"})
    vp = make_voice(msg, limit=300)
    if vp:
        tg_send_voice(chat_id, vp)


def form_setup_start(chat_id):
    _form_mode[chat_id] = {"setup": True, "i": 0}
    tg_send_text(chat_id, "एक-एक जानकारी पूछता हूँ। जो बताइए वह सेव हो जाएगा। बीच में रोकना हो तो बंद लिखिए।")
    _form_ask_next(chat_id)


def form_setup_step(chat_id, text):
    st = _form_mode.get(chat_id)
    if not st or not st.get("setup"):
        return False
    t = (text or "").strip()
    if not t or t.startswith("/"):
        return False
    low = t.lower()
    if low in ("बंद", "रोको", "बस", "stop", "band"):
        _form_mode.pop(chat_id, None)
        tg_send_text(chat_id, "ठीक है, सेटअप रोक दिया। जो सेव हुआ वह रहेगा।")
        return True
    key = FORM_ORDER[st.get("i", 0)]
    if low in ("छोड़ो", "छोड़", "skip", "नहीं", "nahi"):
        pass
    else:
        with _form_lock:
            d = _form_values.setdefault(str(chat_id), {})
            d[key] = t[:300]
            _form_save()
        tg_send_text(chat_id, _form_label(key) + " सेव हो गया।")
    st["i"] = st.get("i", 0) + 1
    _form_ask_next(chat_id)
    return True


def form_plain(chat_id, text):
    t = (text or "").strip()
    if not t:
        return False
    low = t.lower()
    for pref in ("फ़ॉर्म", "फॉर्म", "form"):
        if low.startswith(pref):
            rest = low[len(pref):].strip(" :-")
            if form_command(chat_id, rest):
                return True
            break
    if ("फ़ॉर्म" in t or "फॉर्म" in t or "form" in low) and ("भरन" in t or "भर रह" in t or "भरूँ" in t or "bhar" in low):
        _form_mode[chat_id] = {"setup": False}
        msg = ("ठीक है। जो खाना भरना हो उसका नाम लिखिए - जैसे नाम, पिता का नाम, जन्म तिथि, आधार नंबर, पता, वर्ग, दिव्यांगता, यूडीआईडी, मोबाइल, ईमेल, 10वीं, 12वीं, बैंक। "
               "मैं सिर्फ़ कीमत भेजूँगा, भरना आप खुद करेंगे। मैं किसी साइट पर फ़ॉर्म नहीं भरता और कुछ जमा नहीं करता। बंद करना हो तो बंद लिखिए।")
        tg_send_text(chat_id, msg)
        tg_call("sendChatAction", {"chat_id": chat_id, "action": "record_voice"})
        vp = make_voice("ठीक है। जो खाना भरना हो उसका नाम लिखिए। मैं सिर्फ़ कीमत बताऊँगा, भरना आप खुद करेंगे।", limit=300)
        if vp:
            tg_send_voice(chat_id, vp)
        return True
    in_mode = bool(_form_mode.get(chat_id))
    if in_mode and low in ("सूची", "बैकअप", "मिटाओ", "मदद", "सेट"):
        return form_command(chat_id, low)
    if in_mode and low in ("बंद", "बस", "खत्म", "stop", "band"):
        _form_mode.pop(chat_id, None)
        tg_send_text(chat_id, "फ़ॉर्म मोड बंद।")
        return True
    key = _form_match(t)
    if not key:
        return False
    if not in_mode and len(t) > 25:
        return False
    val = _form_data(chat_id).get(key)
    if not val:
        tg_send_text(chat_id, _form_label(key) + " अभी सेव नहीं है। बताइए तो सेव कर लूँगा, या सेट लिखकर जोड़िए।")
        return True
    return _form_say(chat_id, key, val)


def form_command(chat_id, arg):
    a = (arg or "").strip().lower()
    if a in ("सूची", "list", "सब", "सारी"):
        form_list(chat_id)
        return True
    if a in ("सेट", "setup", "भरो", "जोड़ो", "नया"):
        form_setup_start(chat_id)
        return True
    if a in ("मिटाओ", "clear", "डिलीट", "delete", "हटाओ"):
        with _form_lock:
            _form_values.pop(str(chat_id), None)
            _form_save()
        _form_mode.pop(chat_id, None)
        tg_send_text(chat_id, "आपकी सेव की हुई फ़ॉर्म जानकारी मिटा दी।")
        return True
    if a in ("बैकअप", "backup", "पूरा"):
        form_backup(chat_id)
        return True
    if a in ("मदद", "help"):
        tg_send_text(chat_id, form_help())
        return True
    if a:
        key = _form_match(a)
        if key:
            val = _form_data(chat_id).get(key)
            if not val:
                tg_send_text(chat_id, _form_label(key) + " अभी सेव नहीं है। सेट लिखकर जोड़िए।")
                return True
            return _form_say(chat_id, key, val)
    return False


def open_link(chat_id, url, question):
    if not re.match(r"^https?://", url, re.I):
        url = "https://" + url
    if not re.match(r"^https?://[^\s]+\.[^\s]+", url, re.I):
        tg_send_text(chat_id, "लिंक ठीक नहीं लगा। ऐसे भेजिए: /open https://example.com")
        return
    if not _BROWSER_LOCK.acquire(blocking=False):
        tg_send_text(chat_id, "अभी एक पेज खुल रहा है। एक बार में एक ही पेज खोल सकता हूँ, थोड़ी देर बाद भेजिए।")
        return
    done = {"v": False}

    def later():
        time.sleep(12)
        if not done["v"]:
            tg_send_text(chat_id, "पेज खुल रहा है, थोड़ा इंतज़ार कीजिए...")

    threading.Thread(target=later, daemon=True).start()
    try:
        tg_call("sendChatAction", {"chat_id": chat_id, "action": "typing"})
        try:
            res = _browser_read(url)
        except Exception as e:
            done["v"] = True
            print("open error", repr(e)[:300], flush=True)
            tg_send_text(chat_id, "पेज नहीं खुल पाया। लिंक जाँचिए या थोड़ी देर बाद फिर भेजिए।")
            return
        done["v"] = True
        if res.get("login"):
            tg_send_text(chat_id, "यह पेज खुला, पर इसमें लॉगिन माँगा जा रहा है। मैं लॉगिन नहीं करता, इसलिए यहीं रोक रहा हूँ। लॉगिन के बिना दिखने वाला पेज भेजिए।")
            return
        text = (res.get("text") or "").strip()
        if len(text) < 50:
            tg_send_text(chat_id, "पेज खुला पर उसमें पढ़ने लायक कुछ नहीं मिला। दूसरा लिंक भेजिए।")
            return
        q = question or "इस पेज में क्या लिखा है, छोटे में बताइए।"
        try:
            ans = ask_gemini(OPEN_PROMPT % (res.get("title", ""), res.get("url", url), q, text), system=TG_SYSTEM, lite=True)
        except Exception as e:
            print("open summarize error", repr(e)[:200], flush=True)
            ans = ""
        body = (ans or "").strip() or "पेज खुला, पर जवाब नहीं बन पाया।"
        with _lock:
            _last_reply[chat_id] = body
            h = _sessions.setdefault(chat_id, [])
            h.append({"role": "user", "text": ("लिंक: " + url)[:500]})
            h.append({"role": "model", "text": body[:4000]})
            del h[:-10]
        tg_send_text(chat_id, body)
        tg_call("sendChatAction", {"chat_id": chat_id, "action": "record_voice"})
        vp = make_voice(body)
        if vp:
            tg_send_voice(chat_id, vp)
    finally:
        done["v"] = True
        try:
            _BROWSER_LOCK.release()
        except Exception:
            pass



# ---------------- long PDF books ----------------
BOOK_DIR = "/tmp/books"
BOOK_PAGES_PER_CHUNK = 5
BOOK_CHUNKS_PER_SECTION = 4          # 20 pages per PDF part
BOOK_MAX_PAGES_PER_RUN = 60
BOOK_LOCK = threading.Lock()

BOOK_PROMPT = """आप एक किताब लिख रहे हैं।
विषय: %s
यह भाग संख्या %d है (कुल मिलाकर पेज %d से %d तक)।
पिछले भाग से आगे बढ़िए, बात दोहराइए नहीं।
सरल हिंदी, छोटे वाक्य, पढ़ने लायक सामग्री। शीर्षक और उपशीर्षक दे सकते हैं, पर तारे, हैश या इमोजी नहीं।
लगभग %d शब्द लिखिए। भूमिका या बातचीत नहीं, सीधे सामग्री।"""


def _book_dir(chat_id):
    d = os.path.join(BOOK_DIR, str(chat_id))
    os.makedirs(d, exist_ok=True)
    return d


def _book_state_path(chat_id):
    return os.path.join(BOOK_DIR, "%s.json" % chat_id)


def _book_state(chat_id):
    try:
        with open(_book_state_path(chat_id)) as f:
            return json.load(f)
    except Exception:
        return None


def _book_save_state(chat_id, st):
    try:
        with open(_book_state_path(chat_id), "w") as f:
            json.dump(st, f, ensure_ascii=False)
    except Exception as e:
        print("book state error", repr(e)[:150], flush=True)


def _esc(t):
    return (t or "").replace("&", "&amp;").replace("<", "&lt;").replace(">", "&gt;")


def clean_book_text(t):
    t = re.sub(r"\[DOCX:[^\]]*\]", " ", t or "")
    t = re.sub(r"[*#`_]+", " ", t)
    lines = [l.rstrip() for l in t.splitlines()]
    while lines and (not lines[-1].strip() or lines[-1].strip().endswith("?")):
        lines.pop()
    return "\n".join(lines).strip()


def text_to_pdf(title, body_text, path):
    from playwright.sync_api import sync_playwright
    paras = []
    for line in (body_text or "").splitlines():
        line = line.strip()
        if not line:
            continue
        if len(line) < 60 and not line.endswith(("।", ".", "?", ":")):
            paras.append("<h2>%s</h2>" % _esc(line))
        else:
            paras.append("<p>%s</p>" % _esc(line))
    html = ("<html><head><meta charset='utf-8'><style>"
            "@page{size:A4;margin:1.8cm}"
            "body{font-family:'Lohit Devanagari','Noto Sans Devanagari','Noto Sans',sans-serif;font-size:15pt;line-height:1.75}"
            "h1{font-size:21pt;margin-bottom:12pt}h2{font-size:17pt;margin-top:14pt;margin-bottom:6pt}"
            "p{margin:0 0 8pt 0}</style></head><body><h1>%s</h1>%s</body></html>"
            % (_esc(title), "".join(paras)))
    with sync_playwright() as p:
        b = p.chromium.launch(headless=True, args=["--no-sandbox", "--disable-dev-shm-usage",
                                                   "--disable-gpu", "--no-zygote", "--single-process"])
        try:
            pg = b.new_page()
            pg.set_content(html, wait_until="load")
            pg.pdf(path=path, format="A4", print_background=False)
        finally:
            try:
                b.close()
            except Exception:
                pass
    return path


def pdf_pages(path):
    try:
        from pypdf import PdfReader
        return len(PdfReader(path).pages)
    except Exception as e:
        print("page count error", repr(e)[:150], flush=True)
        return 0


def tg_send_pdf(chat_id, path, caption):
    size = os.path.getsize(path) if os.path.exists(path) else 0
    if size > 45 * 1024 * 1024:
        try:
            from pypdf import PdfReader, PdfWriter
            reader = PdfReader(path)
            half = len(reader.pages) // 2
            for i, (a, b) in enumerate(((0, half), (half, len(reader.pages))), 1):
                w = PdfWriter()
                for pg in reader.pages[a:b]:
                    w.add_page(pg)
                part = path.replace(".pdf", "-%d.pdf" % i)
                with open(part, "wb") as f:
                    w.write(f)
                with open(part, "rb") as f:
                    tg_call("sendDocument", {"chat_id": chat_id, "caption": caption + " (भाग %d)" % i},
                            files={"document": (os.path.basename(part), f, "application/pdf")}, timeout=300)
            return
        except Exception as e:
            print("split error", repr(e)[:200], flush=True)
    try:
        with open(path, "rb") as f:
            tg_call("sendDocument", {"chat_id": chat_id, "caption": caption},
                    files={"document": (os.path.basename(path), f, "application/pdf")}, timeout=300)
    except Exception as e:
        print("send pdf error", repr(e)[:200], flush=True)


def book_run(chat_id, st):
    topic = st["topic"]
    target = int(st.get("target") or 20)
    done = int(st.get("done") or 0)
    section = int(st.get("section") or 1)
    chunk_no = int(st.get("chunk_no") or 0)
    d = _book_dir(chat_id)
    started = time.time()
    run_pages = 0
    section_text = []
    try:
        with open(os.path.join(d, "section_%02d.txt" % section), encoding="utf-8") as f:
            section_text.append(f.read())
    except Exception:
        pass
    failed = False
    while done < target and run_pages < BOOK_MAX_PAGES_PER_RUN:
        try:
            part = ask_gemini(BOOK_PROMPT % (topic, chunk_no + 1, done + 1, done + BOOK_PAGES_PER_CHUNK,
                                             BOOK_PAGES_PER_CHUNK * 260), system=TG_SYSTEM)
        except Exception as e:
            print("book chunk error", repr(e)[:250], flush=True)
            failed = True
            break
        if not part or len(part.strip()) < 200:
            failed = True
            break
        part = clean_book_text(part)
        chunk_no += 1
        with open(os.path.join(d, "chunk_%03d.txt" % chunk_no), "w", encoding="utf-8") as f:
            f.write(part + "\n\n")
        section_text.append(part)
        done += BOOK_PAGES_PER_CHUNK
        run_pages += BOOK_PAGES_PER_CHUNK
        st.update({"done": done, "chunk_no": chunk_no, "section": section})
        _book_save_state(chat_id, st)
        if chunk_no % 2 == 0:
            tg_send_text(chat_id, "भाग %d बन रहा है - अब तक लगभग %d पेज तैयार।" % (section, done))
        if chunk_no % BOOK_CHUNKS_PER_SECTION == 0 and done < target:
            try:
                pdf = os.path.join(d, "part_%02d.pdf" % section)
                text_to_pdf("%s - भाग %d" % (topic, section), "\n\n".join(section_text), pdf)
                pages = pdf_pages(pdf)
                tg_send_pdf(chat_id, pdf, "%s - भाग %d (%d पेज)" % (topic, section, pages))
                tg_send_text(chat_id, "भाग %d तैयार - %d पेज। अगला भाग बन रहा है।" % (section, pages))
            except Exception as e:
                print("book section pdf error", repr(e)[:250], flush=True)
            section_text = []
            section += 1
            st.update({"section": section, "chunk_no": 0})
            _book_save_state(chat_id, st)
            chunk_no = 0
    # close the last section
    if section_text:
        try:
            pdf = os.path.join(d, "part_%02d.pdf" % section)
            text_to_pdf("%s - भाग %d" % (topic, section), "\n\n".join(section_text), pdf)
            pages = pdf_pages(pdf)
            tg_send_pdf(chat_id, pdf, "%s - भाग %d (%d पेज)" % (topic, section, pages))
        except Exception as e:
            print("book final pdf error", repr(e)[:250], flush=True)
    if done >= target:
        try:
            os.remove(_book_state_path(chat_id))
        except Exception:
            pass
        body = "किताब तैयार - %s, कुल लगभग %d पेज।" % (topic, done)
        tg_send_text(chat_id, body)
    elif failed:
        body = ("रुक गया - अब तक लगभग %d पेज बन गए हैं और जो बना है वह भेज दिया। "
                "आगे बढ़ाने के लिए /continue भेजिए।" % done)
        tg_send_text(chat_id, body)
    else:
        body = ("इस बार लगभग %d पेज बने। और चाहिए तो /continue भेजिए।" % done)
        tg_send_text(chat_id, body)
    tg_call("sendChatAction", {"chat_id": chat_id, "action": "record_voice"})
    vp = make_voice(body)
    if vp:
        tg_send_voice(chat_id, vp)


# ---------------- portal login + form filling ----------------
PORTAL_DIR = "/tmp/portal"
PORTAL_LOCK = threading.Lock()

PORTALS = {
    "dsssb": {"name": "DSSSB", "url": "https://dsssbonline.nic.in/", "user": "DSSSB_USER", "pw": "DSSSB_PASS"},
    "ssc": {"name": "SSC", "url": "https://ssc.gov.in/", "user": "SSC_USER", "pw": "SSC_PASS"},
    "rrb": {"name": "RRB", "url": "https://www.rrbonlinereg.co.in/", "user": "RRB_USER", "pw": "RRB_PASS"},
}

PROFILE_FIELDS = [
    (["father", "पिता", "pita", "guardian"], "अजय कुमार"),
    (["mother", "माता", "mata"], "शारदा देवी"),
    (["dob", "birth", "जन्म"], "10/08/2004"),
    (["aadhaar", "aadhar", "आधार"], "897098290635"),
    (["udid", "disability", "दिव्यांग"], "UP2210220020003207"),
    (["email", "ईमेल", "mail"], "azkumar4444@gmail.com"),
    (["mobile", "phone", "मोबाइल", "contact"], "8840808108"),
    (["pincode", "pin code", "पिन"], "262802"),
    (["address", "पता"], "गाँव सिंघाहर, पोस्ट अलीपुर, गोला गोकरन नाथ, ज़िला खीरी, उत्तर प्रदेश"),
    (["surname", "last name"], "Kumar"),
    (["name", "नाम"], "Azad Kumar"),
]


def _portal_dir(chat_id):
    d = os.path.join(PORTAL_DIR, str(chat_id))
    os.makedirs(d, exist_ok=True)
    return d


def _portal_state_path(chat_id):
    return os.path.join(_portal_dir(chat_id), "state.json")


def _portal_load(chat_id):
    try:
        with open(_portal_state_path(chat_id)) as f:
            return json.load(f)
    except Exception:
        return {}


def _portal_save(chat_id, st):
    try:
        with open(_portal_state_path(chat_id), "w") as f:
            json.dump(st, f, ensure_ascii=False)
    except Exception as e:
        print("portal state error", repr(e)[:150], flush=True)


def _portal_creds(key):
    p = PORTALS[key]
    u = (os.environ.get(p["user"]) or _secret_file(p["user"].lower())).strip()
    w = (os.environ.get(p["pw"]) or _secret_file(p["pw"].lower())).strip()
    if not u or not w:
        return None
    return u, w


def _launch_browser(p):
    return p.chromium.launch(headless=True, args=["--no-sandbox", "--disable-dev-shm-usage",
                                                  "--disable-gpu", "--no-zygote", "--single-process"])


def _has_captcha(pg):
    try:
        if "captcha" in (pg.content() or "").lower():
            return True
    except Exception:
        pass
    return False


def _label_for(pg, el):
    try:
        aria = el.get_attribute("aria-label")
        if aria:
            return aria.strip()
        idv = el.get_attribute("id")
        if idv:
            lab = pg.query_selector('label[for="%s"]' % idv)
            if lab:
                return (lab.inner_text() or "").strip()
        txt = el.evaluate("e => { const l = e.closest('label'); if (l) return l.innerText;"
                          " const p = e.parentElement; return p ? p.innerText.slice(0, 90) : ''; }")
        return (txt or "").strip()
    except Exception:
        return ""


def _match_value(hay):
    for keys, val in PROFILE_FIELDS:
        for k in keys:
            if k in hay:
                return val
    return ""


def _mask(v):
    v = str(v)
    if len(v) >= 8 and v.isdigit():
        return v[:4] + "****" + v[-2:]
    return v


def portal_login(chat_id, key):
    p = PORTALS[key]
    creds = _portal_creds(key)
    if not creds:
        tg_send_text(chat_id, "%s का लॉगिन अभी सेट नहीं है। सेट होते ही बता दूँगा।" % p["name"])
        return
    user, password = creds
    from playwright.sync_api import sync_playwright
    with sync_playwright() as pw:
        b = _launch_browser(pw)
        try:
            ctx = b.new_context()
            pg = ctx.new_page()
            pg.goto(p["url"], timeout=60000)
            pg.wait_for_timeout(1500)
            if _has_captcha(pg):
                tg_send_text(chat_id, "%s के लॉगिन पेज पर कैप्चा है। कैप्चा मैं नहीं भर सकता। यह कदम आपको अपने फ़ोन से करना होगा।" % p["name"])
                return
            pwd_el = pg.query_selector("input[type=password]")
            if not pwd_el:
                tg_send_text(chat_id, "%s के पेज पर लॉगिन का खाना नहीं मिला। पेज बदला हो सकता है।" % p["name"])
                return
            user_el = pg.query_selector("input[name*='user' i], input[id*='user' i], input[name*='login' i], input[type=text]")
            if not user_el:
                tg_send_text(chat_id, "यूज़र नेम का खाना नहीं मिला।")
                return
            user_el.fill(user)
            pwd_el.fill(password)
            btn = pg.query_selector("input[type=submit], button[type=submit], input[value*='Login' i]")
            if btn:
                btn.click()
            else:
                pwd_el.press("Enter")
            pg.wait_for_timeout(4000)
            otp_el = pg.query_selector("input[name*='otp' i], input[id*='otp' i], input[placeholder*='otp' i]")
            st = {"portal": key, "stage": "await_otp" if otp_el else "logged_in", "url": pg.url}
            ctx.storage_state(path=os.path.join(_portal_dir(chat_id), "auth.json"))
            _portal_save(chat_id, st)
            if otp_el:
                tg_send_text(chat_id, "%s का यूज़र नेम और पासवर्ड भर दिया। अब OTP आया हो तो ऐसे भेजिए: /otp 123456\nOTP एक बार इस्तेमाल होगा और तुरंत मिट जाएगा।" % p["name"])
            else:
                tg_send_text(chat_id, "%s में लॉगिन हो गया। अब /pages भेजिए।" % p["name"])
        except Exception as e:
            print("portal login error", repr(e)[:300], flush=True)
            tg_send_text(chat_id, "%s में लॉगिन नहीं हो पाया। पेज खुला पर आगे नहीं बढ़ा।" % p["name"])
        finally:
            try:
                b.close()
            except Exception:
                pass


def portal_otp(chat_id, code):
    st = _portal_load(chat_id)
    key = st.get("portal")
    if not key or st.get("stage") != "await_otp":
        tg_send_text(chat_id, "अभी OTP का कोई इंतज़ार नहीं है। पहले /login dsssb भेजिए।")
        return
    p = PORTALS[key]
    auth = os.path.join(_portal_dir(chat_id), "auth.json")
    from playwright.sync_api import sync_playwright
    with sync_playwright() as pw:
        b = _launch_browser(pw)
        try:
            ctx = b.new_context(storage_state=auth if os.path.exists(auth) else None)
            pg = ctx.new_page()
            pg.goto(st.get("url") or p["url"], timeout=60000)
            el = pg.query_selector("input[name*='otp' i], input[id*='otp' i], input[placeholder*='otp' i]")
            if not el:
                tg_send_text(chat_id, "OTP का खाना नहीं मिला। लॉगिन फिर से कीजिए: /login " + key)
                return
            el.fill(code)
            code = None
            btn = pg.query_selector("input[type=submit], button[type=submit], button:has-text('Verify')")
            if btn:
                btn.click()
            else:
                el.press("Enter")
            pg.wait_for_timeout(4000)
            ctx.storage_state(path=auth)
            st["stage"] = "logged_in"
            st["url"] = pg.url
            _portal_save(chat_id, st)
            tg_send_text(chat_id, "%s में लॉगिन पूरा हुआ। अब /pages भेजिए।" % p["name"])
        except Exception as e:
            print("portal otp error", repr(e)[:300], flush=True)
            tg_send_text(chat_id, "OTP लगाने में दिक्कत आई। फिर से /login भेजिए।")
        finally:
            try:
                b.close()
            except Exception:
                pass


def portal_pages(chat_id):
    st = _portal_load(chat_id)
    key = st.get("portal")
    if not key or st.get("stage") != "logged_in":
        tg_send_text(chat_id, "पहले लॉगिन कीजिए: /login dsssb")
        return
    p = PORTALS[key]
    auth = os.path.join(_portal_dir(chat_id), "auth.json")
    from playwright.sync_api import sync_playwright
    with sync_playwright() as pw:
        b = _launch_browser(pw)
        try:
            ctx = b.new_context(storage_state=auth if os.path.exists(auth) else None)
            pg = ctx.new_page()
            pg.goto(st.get("url") or p["url"], timeout=60000)
            pg.wait_for_timeout(1500)
            links = []
            for a in pg.query_selector_all("a"):
                try:
                    if not a.is_visible():
                        continue
                    t = (a.inner_text() or "").strip().replace("\n", " ")
                    href = a.get_attribute("href") or ""
                    if t and len(t) < 80 and href and not href.startswith("#"):
                        if (t, href) not in links:
                            links.append((t, href))
                except Exception:
                    continue
            links = links[:12]
            st["links"] = links
            st["url"] = pg.url
            _portal_save(chat_id, st)
            if not links:
                tg_send_text(chat_id, "पोर्टल पर कोई लिंक नहीं दिखा। पेज बदला हो सकता है।")
                return
            lines = ["%s पर ये लिंक दिख रहे हैं:" % p["name"]]
            for i, (t, _h) in enumerate(links, 1):
                lines.append("%d - %s" % (i, t))
            lines.append("")
            lines.append("जिसे खोलना हो, उसका नंबर भेजिए: /fill 3")
            tg_send_text(chat_id, "\n".join(lines))
        except Exception as e:
            print("portal pages error", repr(e)[:300], flush=True)
            tg_send_text(chat_id, "पोर्टल के पेज नहीं खुल पाए।")
        finally:
            try:
                b.close()
            except Exception:
                pass


def portal_fill(chat_id, num):
    st = _portal_load(chat_id)
    key = st.get("portal")
    if not key or st.get("stage") != "logged_in":
        tg_send_text(chat_id, "पहले लॉगिन कीजिए: /login dsssb")
        return
    links = st.get("links") or []
    if not links or not str(num).isdigit() or not (1 <= int(num) <= len(links)):
        tg_send_text(chat_id, "पहले /pages भेजिए, फिर उसका नंबर: /fill 3")
        return
    p = PORTALS[key]
    title, href = links[int(num) - 1]
    auth = os.path.join(_portal_dir(chat_id), "auth.json")
    from playwright.sync_api import sync_playwright
    with sync_playwright() as pw:
        b = _launch_browser(pw)
        try:
            ctx = b.new_context(storage_state=auth if os.path.exists(auth) else None)
            pg = ctx.new_page()
            target = href if href.startswith("http") else p["url"].rstrip("/") + "/" + href.lstrip("/")
            pg.goto(target, timeout=60000)
            pg.wait_for_timeout(2000)
            low_url = (pg.url or "").lower()
            body = (pg.content() or "").lower()
            if "errorpage" in low_url or "system administrator" in body:
                tg_send_text(chat_id, "पोर्टल ने त्रुटि वाला पेज दिखाया। यह पोर्टल की गड़बड़ी है, मैं दोबारा कोशिश नहीं करूँगा।")
                return
            if _has_captcha(pg):
                tg_send_text(chat_id, "इस पेज पर कैप्चा है। यह मैं नहीं भर सकता - यह कदम आपको अपने फ़ोन से करना होगा।")
                return
            filled = []
            unmatched = []
            for el in pg.query_selector_all("input, select, textarea"):
                try:
                    t = (el.get_attribute("type") or "").lower()
                    if t in ("hidden", "submit", "button", "checkbox", "radio", "file", "password", "image", "reset"):
                        continue
                    if not el.is_visible():
                        continue
                    lab = _label_for(pg, el)
                    hay = " ".join([lab or "", el.get_attribute("name") or "", el.get_attribute("id") or "",
                                    el.get_attribute("placeholder") or ""]).lower()
                    val = _match_value(hay)
                    if not val:
                        if lab and len(unmatched) < 12:
                            unmatched.append(lab[:60])
                        continue
                    tag = el.evaluate("e => e.tagName.toLowerCase()")
                    if tag == "select":
                        try:
                            el.select_option(label=val)
                        except Exception:
                            continue
                    else:
                        el.fill(val)
                    filled.append((lab or hay[:40], val))
                except Exception:
                    continue
            st["filled"] = filled
            st["await_yes"] = bool(filled)
            st["yes_at"] = time.time()
            st["fill_url"] = pg.url
            _portal_save(chat_id, st)
            ctx.storage_state(path=auth)
            if not filled:
                tg_send_text(chat_id, "इस पेज पर मुझे अपनी जानकारी वाले खाने नहीं मिले। यह पेज शायद पहला कदम नहीं है।")
                return
            _fpdf = os.path.join(_portal_dir(chat_id), "filled_form.pdf")
            _pdf_ok = False
            try:
                pg.pdf(path=_fpdf, format="A4", print_background=False)
                _pdf_ok = os.path.exists(_fpdf) and os.path.getsize(_fpdf) > 1000
            except Exception as e:
                print("filled pdf error", repr(e)[:200], flush=True)
            lines = ["%s - भरे गए खाने:" % title]
            for lab, val in filled:
                lines.append("%s - %s" % (lab, val))
            if unmatched:
                lines.append("")
                lines.append("जो खाने मैं नहीं भर पाया:")
                for u in unmatched:
                    lines.append("- " + u)
            lines.append("")
            lines.append("जमा कर दूँ?")
            lines.append("")
            lines.append("सब ठीक लगे तो हाँ लिखिए - तभी जमा करूँगा। हाँ नहीं लिखा तो कुछ जमा नहीं होगा।")
            lines.append("")
            lines.append("पूरा फ़ॉर्म PDF में और आवाज़ में भी भेज रहा हूँ - सुनकर हर खाना जाँच लीजिए।")
            tg_send_text(chat_id, "\n".join(lines))
            tg_call("sendChatAction", {"chat_id": chat_id, "action": "record_voice"})
            if _pdf_ok:
                try:
                    tg_send_document(chat_id, _fpdf, "bhara_hua_form.pdf")
                except Exception as e:
                    print("filled pdf send error", repr(e)[:200], flush=True)
            _speak = ("%s में भरे खाने। " % title) + "। ".join("%s - %s" % (l, v) for l, v in filled)
            if unmatched:
                _speak = _speak + "। जो खाने नहीं भर पाया: " + "। ".join(unmatched[:8])
            _speak = _speak + "। जमा कर दूँ? हाँ लिखिए तो जमा करूँगा, वरना कुछ नहीं होगा।"
            vp = make_voice(_speak, limit=1200)
            if vp:
                tg_send_voice(chat_id, vp)
        except Exception as e:
            print("portal fill error", repr(e)[:300], flush=True)
            tg_send_text(chat_id, "यह पेज भरने में दिक्कत आई।")
        finally:
            try:
                b.close()
            except Exception:
                pass


def portal_submit(chat_id, confirmed=False):
    st = _portal_load(chat_id)
    key = st.get("portal")
    fresh = bool(st.get("await_yes")) and (time.time() - float(st.get("yes_at") or 0) <= 600)
    if not confirmed or not key or not fresh:
        tg_send_text(chat_id, "कुछ जमा नहीं किया। पहले /fill से फ़ॉर्म भरिए, सूची दिखूँगा, फिर हाँ लिखिए।")
        return
    st["await_yes"] = False
    st["yes_at"] = 0
    _portal_save(chat_id, st)
    p = PORTALS[key]
    auth = os.path.join(_portal_dir(chat_id), "auth.json")
    from playwright.sync_api import sync_playwright
    with sync_playwright() as pw:
        b = _launch_browser(pw)
        try:
            ctx = b.new_context(storage_state=auth if os.path.exists(auth) else None)
            pg = ctx.new_page()
            pg.goto(st.get("fill_url") or p["url"], timeout=60000)
            btn = pg.query_selector("input[type=submit], button[type=submit]")
            if not btn:
                tg_send_text(chat_id, "सबमिट का बटन नहीं मिला। कुछ भी सबमिट नहीं हुआ।")
                return
            btn.click()
            pg.wait_for_timeout(4000)
            low_url = (pg.url or "").lower()
            body = (pg.content() or "").lower()
            if "errorpage" in low_url or "system administrator" in body:
                tg_send_text(chat_id, "पोर्टल ने सबमिट पर त्रुटि दिखाई। आवेदन जमा नहीं हुआ लगता है।")
                return
            ack_pdf = os.path.join(_portal_dir(chat_id), "ack.pdf")
            _ack_ok = False
            try:
                pg.pdf(path=ack_pdf, format="A4", print_background=False)
                _ack_ok = os.path.exists(ack_pdf) and os.path.getsize(ack_pdf) > 1000
            except Exception as e:
                print("ack pdf error", repr(e)[:200], flush=True)
            shot = os.path.join(_portal_dir(chat_id), "after_submit.png")
            try:
                pg.screenshot(path=shot, full_page=True)
            except Exception:
                shot = None
            st["await_yes"] = False
            _portal_save(chat_id, st)
            tg_send_text(chat_id, "सबमिट कर दिया। पोर्टल ने जो पेज दिया, उसकी PDF और स्क्रीनशॉट भेज रहा हूँ - जाँच लीजिए।")
            if _ack_ok:
                try:
                    tg_send_document(chat_id, ack_pdf, "portal_acknowledgement.pdf")
                except Exception as e:
                    print("ack pdf send error", repr(e)[:200], flush=True)
            if shot and os.path.exists(shot):
                try:
                    with open(shot, "rb") as f:
                        tg_call("sendPhoto", {"chat_id": chat_id, "caption": "सबमिट के बाद का पेज"},
                                files={"photo": ("after_submit.png", f, "image/png")}, timeout=180)
                except Exception:
                    pass
        except Exception as e:
            print("portal submit error", repr(e)[:300], flush=True)
            tg_send_text(chat_id, "सबमिट करते समय दिक्कत आई। कुछ भी जमा हुआ हो तो पोर्टल पर जाँच लीजिए।")
        finally:
            try:
                b.close()
            except Exception:
                pass


def portal_logout(chat_id):
    for f in ("auth.json", "state.json"):
        try:
            os.remove(os.path.join(_portal_dir(chat_id), f))
        except Exception:
            pass
    tg_send_text(chat_id, "पोर्टल का सेशन मिटा दिया।")


# ---------------- slide + narration video ----------------
VIDEO_DIR = "/tmp/video"
VIDEO_LOCK = threading.Lock()

VIDEO_PROMPT = """विषय: %s
YouTube के लिए %d मिनट का हिंदी वीडियो बनाना है। सिर्फ़ JSON दीजिए:
{"segments":[{"title":"स्लाइड का शीर्षक","bullets":["छोटी बात","छोटी बात","छोटी बात"],"narration":"इस स्लाइड के लिए बोलने वाला पाठ, सरल हिंदी, 35 से 50 शब्द"}]}
हर स्लाइड लगभग 30 सेकंड की हो। %d स्लाइड दीजिए। भाषा सरल, वाक्य छोटे।"""


def _video_dir(chat_id):
    d = os.path.join(VIDEO_DIR, str(chat_id))
    os.makedirs(d, exist_ok=True)
    return d


def slide_png(title, bullets, path):
    from playwright.sync_api import sync_playwright
    items = "".join("<li>%s</li>" % _esc(b) for b in bullets[:4])
    html = ("<html><head><meta charset='utf-8'><style>"
            "@page{margin:0}body{margin:0;width:1280px;height:720px;box-sizing:border-box;padding:56px 72px;"
            "font-family:'Lohit Devanagari','Noto Sans Devanagari',sans-serif;background:#ffffff;color:#000000}"
            "h1{font-size:60px;line-height:1.2;margin:0 0 32px 0;border-bottom:8px solid #000;padding-bottom:16px}"
            "ul{margin:0;padding-left:44px}li{font-size:40px;line-height:1.45;margin-bottom:20px}"
            "</style></head><body><h1>%s</h1><ul>%s</ul></body></html>" % (_esc(title), items))
    with sync_playwright() as p:
        b = _launch_browser(p)
        try:
            pg = b.new_page(viewport={"width": 1280, "height": 720})
            pg.set_content(html, wait_until="load")
            pg.screenshot(path=path, clip={"x": 0, "y": 0, "width": 1280, "height": 720})
        finally:
            try:
                b.close()
            except Exception:
                pass
    return path


VIDEO_JOB = {}


def video_mb_per_min():
    p = os.path.join(_video_dir(0), "demo.mp4")
    try:
        if os.path.exists(p) and os.path.getsize(p) > 10000:
            return os.path.getsize(p) / 1048576.0 / 2.0
    except Exception:
        pass
    return 2.0


def build_video(chat_id, topic, minutes, out_name="video.mp4"):
    d = _video_dir(chat_id)
    seg_count = max(2, int(minutes * 2))
    data = json_gemini(VIDEO_PROMPT % (topic, minutes, seg_count))
    segs = (data.get("segments") or [])[:seg_count]
    if not segs:
        return None, 0, 0, "स्लाइड नहीं बन पाईं।"
    img_lines = []
    aud_lines = []
    made = 0
    for i, seg in enumerate(segs):
        title = str(seg.get("title") or "बिंदु %d" % (i + 1))
        bullets = [str(b) for b in (seg.get("bullets") or [])][:4]
        narr = str(seg.get("narration") or title)
        png = os.path.join(d, "s%03d.png" % i)
        try:
            slide_png(title, bullets, png)
        except Exception as e:
            print("slide error", repr(e)[:200], flush=True)
            continue
        wav = gemini_tts_wav(narr)
        if not wav:
            wav = gtts_mp3(narr)
        if not wav:
            continue
        try:
            dur = 10.0
            if wav.endswith(".wav"):
                with wave.open(wav, "rb") as w:
                    dur = w.getnframes() / float(w.getframerate())
            else:
                dur = max(6.0, len(narr) / 12.0)
        except Exception:
            dur = 10.0
        img_lines.append("file '%s'" % png)
        img_lines.append("duration %.2f" % (dur + 0.6))
        aud_lines.append("file '%s'" % wav)
        made += 1
        if made % 2 == 0:
            tg_send_text(chat_id, "स्लाइड %d/%d तैयार।" % (made, len(segs)))
    if made < 2:
        return None, 0, 0, "स्लाइड नहीं बन पाईं।"
    img_lines.append("file '%s'" % os.path.join(d, "s%03d.png" % (made - 1)))
    with open(os.path.join(d, "imgs.txt"), "w") as f:
        f.write("\n".join(img_lines) + "\n")
    with open(os.path.join(d, "auds.txt"), "w") as f:
        f.write("\n".join(aud_lines) + "\n")
    out = os.path.join(d, out_name)
    cmd = [_ffmpeg(), "-y", "-f", "concat", "-safe", "0", "-i", os.path.join(d, "imgs.txt"),
           "-f", "concat", "-safe", "0", "-i", os.path.join(d, "auds.txt"),
           "-r", "4", "-pix_fmt", "yuv420p", "-c:v", "libx264", "-preset", "ultrafast", "-crf", "30",
           "-threads", "1", "-c:a", "aac", "-b:a", "64k", "-ar", "44100", "-ac", "1", "-shortest", out]
    t0 = time.time()
    p = subprocess.run(cmd, capture_output=True, text=True, timeout=5400)
    secs = round(time.time() - t0, 1)
    if p.returncode != 0:
        print("video ffmpeg fail", p.stderr[-400:], flush=True)
        return None, 0, secs, "वीडियो बनाने में गड़बड़ी आई।"
    size = os.path.getsize(out) if os.path.exists(out) else 0
    return out, size, secs, ""


def tg_send_video(chat_id, path, caption):
    try:
        with open(path, "rb") as f:
            tg_call("sendVideo", {"chat_id": chat_id, "caption": caption, "supports_streaming": True},
                    files={"video": (os.path.basename(path), f, "video/mp4")}, timeout=600)
    except Exception as e:
        print("send video error", repr(e)[:200], flush=True)


# ---------------- photo tools: pdf, resize, kb, print ----------------
PHOTO_DIR = "/tmp/photo"


def _photo_dir(chat_id):
    d = os.path.join(PHOTO_DIR, str(chat_id))
    os.makedirs(d, exist_ok=True)
    return d


def _open_image(data):
    from PIL import Image
    im = Image.open(io.BytesIO(data))
    if im.mode not in ("RGB", "L"):
        im = im.convert("RGB")
    return im


def _kb_words(n):
    return "%d किलोबाइट" % int(round(n / 1024.0))


def _save_under_kb(im, path, target_kb):
    from PIL import Image
    work = im.copy()
    for _ in range(9):
        for q in (88, 78, 68, 58, 48, 38, 28, 20):
            work.save(path, "JPEG", quality=q, optimize=True)
            if os.path.getsize(path) <= target_kb * 1024:
                return True
        work = work.resize((max(200, int(work.width * 0.8)), max(200, int(work.height * 0.8))), Image.LANCZOS)
    return os.path.getsize(path) <= target_kb * 1024


def _fit_px(im, w, h):
    from PIL import Image
    src_ratio = im.width / float(im.height)
    dst_ratio = w / float(h)
    if src_ratio > dst_ratio:
        new_h = h
        new_w = int(round(h * src_ratio))
    else:
        new_w = w
        new_h = int(round(w / src_ratio))
    im2 = im.resize((new_w, new_h), Image.LANCZOS)
    left = (new_w - w) // 2
    top = (new_h - h) // 2
    return im2.crop((left, top, left + w, top + h))


def _a4_page(im, path, margin_cm=1.5, dpi=300):
    from PIL import Image
    pw, ph = int(21.0 / 2.54 * dpi), int(29.7 / 2.54 * dpi)
    m = int(margin_cm / 2.54 * dpi)
    page = Image.new("RGB", (pw, ph), "white")
    max_w, max_h = pw - 2 * m, ph - 2 * m
    scale = min(max_w / float(im.width), max_h / float(im.height))
    nw, nh = max(1, int(im.width * scale)), max(1, int(im.height * scale))
    pic = im.resize((nw, nh), Image.LANCZOS)
    page.paste(pic, ((pw - nw) // 2, (ph - nh) // 2))
    page.save(path, "PDF", resolution=dpi)
    return pw, ph


def photo_tools(chat_id, data, caption):
    """Returns (reply_text, file_path, file_kind) or (None, None, None) if not a photo request."""
    cap = (caption or "").lower()
    if not cap:
        return None, None, None
    d = _photo_dir(chat_id)
    try:
        im = _open_image(data)
    except Exception as e:
        print("photo open error", repr(e)[:200], flush=True)
        return "फ़ोटो नहीं खुल पाई। दूबारा भेजिए।", None, None
    w, h = im.size
    m = re.search(r"(\d{2,4})\s*(?:x|×|by)\s*(\d{2,4})", cap)
    kb = re.search(r"(\d{1,3})\s*(?:kb|केबी|किलोबाइट)", cap)
    if kb:
        target = int(kb.group(1))
        out = os.path.join(d, "photo_%dkb.jpg" % target)
        ok = _save_under_kb(im, out, target)
        size = os.path.getsize(out)
        txt = ("फ़ोटो तैयार - %s, और चौड़ाई %d, ऊँचाई %d पिक्सल।" % (_kb_words(size), w, h))
        if not ok:
            txt = ("%d किलोबाइट तक नहीं ला पाया, अभी %s है। थोड़ा और छोटा आकार माँगिए।" % (target, _kb_words(size)))
        return txt, out, "photo"
    if m:
        tw, th = int(m.group(1)), int(m.group(2))
        im2 = _fit_px(im, tw, th)
        out = os.path.join(d, "photo_%dx%d.jpg" % (tw, th))
        im2.save(out, "JPEG", quality=90, optimize=True)
        return ("फ़ोटो %d गुणा %d पिक्सल की बन गई, %s।" % (tw, th, _kb_words(os.path.getsize(out)))), out, "photo"
    if "print" in cap or "प्रिंट" in cap or "a4" in cap:
        out = os.path.join(d, "print.pdf")
        _a4_page(im, out, margin_cm=1.5)
        return ("प्रिंट के लिए A4 पेज बन गया, फ़ोटो बीच में, चारों तरफ़ डेढ़ सेंटीमीटर जगह। फ़ाइल %s की है।" % _kb_words(os.path.getsize(out))), out, "pdf"
    if "pdf" in cap:
        out = os.path.join(d, "photo.pdf")
        _a4_page(im, out, margin_cm=1.0)
        return ("फ़ोटो का PDF बन गया, A4 पेज पर। फ़ाइल %s की है।" % _kb_words(os.path.getsize(out))), out, "pdf"
    return None, None, None



DAILY_CA_HOUR = int(os.environ.get("DAILY_CA_HOUR", "8"))
CA_FILE = os.environ.get("CA_FILE", "/app/daily_ca.json")
_CA = {"date": "", "text": "", "chat": None, "sent_date": ""}


def _ca_load():
    try:
        with open(CA_FILE) as f:
            d = json.load(f)
        if isinstance(d, dict):
            for k in ("date", "text", "chat", "sent_date"):
                if k in d:
                    _CA[k] = d[k]
    except Exception:
        pass


def _ca_save():
    try:
        with open(CA_FILE, "w") as f:
            json.dump(_CA, f, ensure_ascii=False)
    except Exception as e:
        print("ca save error", repr(e)[:120], flush=True)


def _ist_now():
    return datetime.datetime.utcnow() + datetime.timedelta(hours=5, minutes=30)


def daily_ca(force=False):
    """आज का करेंट अफेयर्स - दिन में एक बार तैयार, फिर वही दोहराया जाता है।"""
    today = _ist_now().strftime("%d-%m-%Y")
    if not force and _CA.get("date") == today and _CA.get("text"):
        return _CA["text"]
    if not live:
        return ""
    text = ""
    try:
        res = live.answer([c for c, _ in _clients()], LIVE_MODELS,
                          "आज के मुख्य करेंट अफेयर्स और दिन की बड़ी खबरें", want_news=True)
        if res.get("ok"):
            text = live.format_reply(res)
    except Exception as e:
        print("daily ca error", repr(e)[:150], flush=True)
    if text:
        _CA["date"] = today
        _CA["text"] = text
        _ca_save()
    return text


def ca_thread():
    """रोज़ सुबह करेंट अफेयर्स तैयार करके आज़ाद को भेजिए।"""
    _ca_load()
    while True:
        try:
            now = _ist_now()
            today = now.strftime("%d-%m-%Y")
            if now.hour == DAILY_CA_HOUR and now.minute < 15 and _CA.get("sent_date") != today:
                text = daily_ca(force=True)
                chat = _CA.get("chat") or os.environ.get("TELEGRAM_CHAT_ID")
                if text and chat:
                    tg_send_text(chat, "आज का करेंट अफेयर्स\n\n" + text)
                    _CA["sent_date"] = today
                    _ca_save()
                    print("daily ca sent", today, flush=True)
        except Exception as e:
            print("ca thread error", repr(e)[:150], flush=True)
        time.sleep(120)


if TELEGRAM_TOKEN:
    threading.Thread(target=ca_thread, daemon=True).start()


def tg_handle(update):
    try:
        msg = update.get("message") or update.get("edited_message")
        if not msg:
            return
        chat = msg.get("chat") or {}
        chat_id = chat.get("id")
        if not chat_id:
            return
        _VOICE_CHAT.set(chat_id)
        if _CA.get("chat") != chat_id:
            _CA["chat"] = chat_id
            _ca_save()
        text = (msg.get("text") or "").strip()
        low = text.lower()
        if song_route(chat_id, text):
            return
        _gt = (text or "").strip()
        if _gt:
            _gl = _gt.lower()
            if ("स्त्रीलिंग" in _gt) or ("लड़की की तरह" in _gt) or ("लड़की जैसे" in _gt and "बात" in _gt) or ("girl" in _gl and ("talk" in _gl or "like" in _gl or "manner" in _gl)) or ("ladki jaisi" in _gl):
                with _gender_lock:
                    GENDER[str(chat_id)] = "f"
                    _gender_save()
                _gm = "ठीक है, अब लड़की की तरह बात करूँगी - स्त्रीलिंग में और उसी लहजे की आवाज़ में। वापस लड़के की तरह बोलना हो तो लड़के की तरह बात करो लिखिए।"
                tg_send_text(chat_id, _gm)
                tg_call("sendChatAction", {"chat_id": chat_id, "action": "record_voice"})
                _gv = make_voice(_gm, limit=300, voice="Kore")
                if _gv:
                    tg_send_voice(chat_id, _gv)
                return
            if ("पुल्लिंग" in _gt) or ("लड़के की तरह" in _gt) or ("ladke jaisi" in _gl) or ("boy" in _gl and ("talk" in _gl or "like" in _gl or "manner" in _gl)):
                with _gender_lock:
                    GENDER[str(chat_id)] = "m"
                    _gender_save()
                _gm = "ठीक है, अब लड़के की तरह बात करूँगा।"
                tg_send_text(chat_id, _gm)
                tg_call("sendChatAction", {"chat_id": chat_id, "action": "record_voice"})
                _gv = make_voice(_gm, limit=300)
                if _gv:
                    tg_send_voice(chat_id, _gv)
                return
        _tn = tone_of(text)
        if _tn:
            TONE_STATE[chat_id] = _tn

        if low.startswith("/start") or low == "start":
            with _lock:
                _sessions.pop(chat_id, None)
                _last_reply.pop(chat_id, None)
                DIL_STATE.pop(chat_id, None)
            tg_send_text(chat_id, WELCOME)
            return
        if low.startswith("/help") or text == "मदद":
            tg_send_text(chat_id, HELP)
            return
        if low.startswith("/new") or low.startswith("/naya") or text == "नई बातचीत":
            with _lock:
                _sessions.pop(chat_id, None)
                _last_reply.pop(chat_id, None)
                DIL_STATE.pop(chat_id, None)
            tg_send_text(chat_id, "नई बातचीत शुरू हो गई। अब अपना सवाल पूछिए।")
            return
        if form_setup_step(chat_id, text):
            return
        if form_plain(chat_id, text):
            return
        if low.startswith("/form") or text in ("फ़ॉर्म सहायक", "फॉर्म सहायक"):
            parts = text.split(maxsplit=1)
            arg = parts[1].strip().lower() if len(parts) > 1 else ""
            if form_command(chat_id, arg):
                return
            if arg and not text.startswith("फ़ॉर्म") and not text.startswith("फॉर्म"):
                key = PORTAL_ALIASES.get(arg)
                if key:
                    tg_send_text(chat_id, PORTAL_STEPS[key] + PORTAL_TAIL)
                    tg_send_text(chat_id, "आपकी जानकारी, एक-एक लाइन में:\n\n" + FORM_TEXT)
                else:
                    tg_send_text(chat_id, "फ़ॉर्म सहायक - " + arg + "\n\n" + FORM_TEXT)
                return
            tg_send_text(chat_id, FORM_TEXT)
            return
        if text in ("क्विज़", "क्विज") and not low.startswith("/"):
            text = "/quiz"
            low = "/quiz"
        if text in ("नौकरी", "नौकरियाँ"):
            text = "/jobs"
            low = "/jobs"
        if text == "नोट्स":
            tg_send_text(chat_id, "किस विषय के नोट्स चाहिए? ऐसे लिखिए: /notes भारतीय संविधान")
            return
        if low.startswith("/samjhao") or text.startswith("समझाओ"):
            q = text
            for pref in ("/samjhao", "समझाओ"):
                if q.lower().startswith(pref):
                    q = q[len(pref):]
                    break
            q = q.strip(" :,-")
            if not q:
                tg_send_text(chat_id, "क्या समझाना है? ऐसे लिखिए: /samjhao 284 को 4 से भाग दो")
                return
            tg_call("sendChatAction", {"chat_id": chat_id, "action": "typing"})
            hint = arith_hint(q)
            ask = q if not hint else (q + "\n\n(जाँच के लिए: " + hint + " - अंत में यही उत्तर बताइए।)")
            try:
                ans = ask_gemini(ask, system=SAMJHAO_SYSTEM)
            except Exception as e:
                print("samjhao error", repr(e)[:200], flush=True)
                ans = ""
            if ans and len(ans) > 80:
                try:
                    fixed = ask_gemini(ARITH_CHECK % ans, system="आप गणित के शिक्षक हैं और गलतियाँ पकड़ते हैं।")
                    if fixed and len(fixed.strip()) > 80:
                        ans = fixed
                except Exception as e:
                    print("samjhao check error", repr(e)[:200], flush=True)
            body = (ans or "").strip() or "अभी समझा नहीं पाया। थोड़ी देर बाद फिर भेजिए।"
            body = clean_book_text(body)
            if hint:
                body = body.rstrip() + "\nजाँच - " + hint + "।"
            tg_send_text(chat_id, body)
            tg_call("sendChatAction", {"chat_id": chat_id, "action": "record_voice"})
            vp = make_voice(body, limit=1500)
            if vp:
                tg_send_voice(chat_id, vp)
            return
        if low.startswith("/maths") or low.startswith("/ganit") or low.startswith("/hisab") \
                or low.startswith("/गणित") or text.startswith("गणित") or text.startswith("हिसाब"):
            q = text
            for pref in ("/maths", "/ganit", "/hisab", "/गणित", "गणित", "हिसाब"):
                if q.lower().startswith(pref):
                    q = q[len(pref):]
                    break
            q = q.strip(" :,-।")
            if not q:
                tg_send_text(chat_id, maths.TOPICS_HELP)
                return
            tg_call("sendChatAction", {"chat_id": chat_id, "action": "typing"})
            try:
                res = maths.answer(q, ask=ask_gemini, system=MATHS_SYSTEM,
                                   check_system=MATHS_CHECK, check_sys=MATHS_SYSTEM)
            except Exception as e:
                print("maths error", repr(e)[:200], flush=True)
                res = None
            if not res:
                tg_send_text(chat_id, "यह सवाल अभी समझ नहीं पाया। थोड़ा साफ़ लिखिए, जैसे - /maths 500 का 20 प्रतिशत कितना है")
                return
            body = maths_text(res["text"])
            tg_send_text(chat_id, body)
            tg_call("sendChatAction", {"chat_id": chat_id, "action": "record_voice"})
            vp = make_voice(body, limit=1500)
            if vp:
                tg_send_voice(chat_id, vp)
            with _lock:
                _last_reply[chat_id] = body
            return
        if low.startswith("/aawaz") or low.startswith("/awaaz") or low.startswith("/आवाज़") \
                or low.startswith("/avaj") or text.startswith("आवाज़ बदल"):
            arg = text
            for pref in ("/aawaz", "/awaaz", "/आवाज़", "/avaj", "आवाज़ बदल"):
                if arg.lower().startswith(pref):
                    arg = arg[len(pref):]
                    break
            arg = arg.strip(" :,-।")
            if arg in ("1", "2", "3"):
                with _voice_lock:
                    VOICE_PICK[str(chat_id)] = arg
                    _voice_save()
                body = "ठीक है, अब आवाज़ %s चालू है - %s।" % (arg, voice_label(arg))
                tg_send_text(chat_id, body)
                tg_call("sendChatAction", {"chat_id": chat_id, "action": "record_voice"})
                vp = make_voice("नमस्ते आज़ाद। यह मेरी नई आवाज़ है। अब आगे जो भी सुनाऊँगा, इसी आवाज़ में सुनाऊँगा।", limit=400)
                if vp:
                    tg_send_voice(chat_id, vp)
                return
            pick = VOICE_PICK.get(str(chat_id))
            lines = ["आवाज़ चुनिए - यही आवाज़ हर आवाज़ वाले जवाब में चलेगी।", ""]
            for key, name, lbl in VOICE_OPTIONS:
                now = ""
                if pick == key:
                    now = "  - अभी चालू"
                elif not pick and name == VOICE_DEFAULT:
                    now = "  - अभी चालू (सामान्य)"
                lines.append("%s. %s%s" % (key, lbl, now))
            lines.append("")
            lines.append("बदलने के लिए: /aawaz 1 या /aawaz 2 या /aawaz 3")
            tg_send_text(chat_id, "\n".join(lines))
            return
        if dil and (low.startswith("/dil") or low.startswith("/दिल") or text.startswith("दिल मोड")):
            q = text
            for pref in ("/dil", "/दिल", "दिल मोड"):
                if q.lower().startswith(pref):
                    q = q[len(pref):]
                    break
            q = q.strip(" :,-।")
            st = dil_state(chat_id)
            if q.lower() in ("बंद", "band", "off", "stop", "बंद करो"):
                st["on"] = False
                st["history"] = []
                TONE_STATE[chat_id] = "normal"
                tg_send_text(chat_id, "ठीक है, बंद। जब मन करे, बस कह दीजिए - प्यार से बात करो। मैं यहीं हूँ।")
                return
            if not q:
                st["on"] = True
                st["history"] = []
                tg_send_text(chat_id, dil.HELP)
                return
            st["on"] = True
            dil_reply(chat_id, q)
            return
        if low.startswith("/seedha") or low.startswith("/sidha") or low.startswith("/सीधा") \
                or text.startswith("सीधा "):
            q = text
            for pref in ("/seedha", "/sidha", "/सीधा", "सीधा"):
                if q.lower().startswith(pref):
                    q = q[len(pref):]
                    break
            q = q.strip(" :,-।")
            if not q:
                tg_send_text(chat_id, SEEDHA_HELP)
                return
            tg_call("sendChatAction", {"chat_id": chat_id, "action": "typing"})
            try:
                body = seedha_answer(q)
            except Exception as e:
                print("seedha error", repr(e)[:200], flush=True)
                body = ""
            if not body:
                tg_send_text(chat_id, "अभी जवाब नहीं बन पाया। थोड़ी देर बाद फिर भेजिए।")
                return
            tg_send_text(chat_id, body)
            tg_call("sendChatAction", {"chat_id": chat_id, "action": "record_voice"})
            vp = make_voice(body)
            if vp:
                tg_send_voice(chat_id, vp)
            with _lock:
                _last_reply[chat_id] = body
            return
        if deepdive and (low.startswith("/deepvoice") or low.startswith("/डीपआवाज़") or text == "डीप डाइव आवाज़ में"):
            arg = text.split(maxsplit=1)[1].strip() if len(text.split()) > 1 else ""
            deep_voice(chat_id, arg)
            return
        if deepdive and (low.startswith("/deepword") or low.startswith("/डीपफाइल") or text == "डीप डाइव फाइल"):
            deep_word(chat_id)
            return
        if deepdive and (low.startswith("/deepdive") or low.startswith("/deep") or low.startswith("/डीप")
                         or text.startswith("डीप डाइव") or low.startswith("deep dive")):
            q = text
            for pref in ("/deepdive", "/deep", "/डीपडाइव", "/डीप", "डीप डाइव", "deep dive"):
                if q.lower().startswith(pref):
                    q = q[len(pref):]
                    break
            q = q.strip(" :,-।")
            if not q:
                tg_send_text(chat_id, DEEP_HELP)
                return
            if chat_id in DEEP_RUNNING:
                tg_send_text(chat_id, "एक डीप डाइव पहले से बन रहा है। उसके खत्म होने का इंतज़ार कीजिए।")
                return
            DEEP_RUNNING.add(chat_id)
            try:
                deep_dive(chat_id, q)
            except Exception as e:
                print("deep dive handler error", repr(e)[:300], flush=True)
                tg_send_text(chat_id, "डीप डाइव बनाने में दिक्कत आई। थोड़ी देर बाद फिर भेजिए।")
            finally:
                DEEP_RUNNING.discard(chat_id)
            return
        if low.startswith("/video"):
            parts = text.split(maxsplit=2)
            if len(parts) < 2:
                tg_send_text(chat_id, "किस विषय पर वीडियो बनाना है? ऐसे लिखिए: /video भारतीय संविधान 5")
                return
            topic = parts[1].strip()
            minutes = 2
            if len(parts) > 2 and parts[2].strip().isdigit():
                minutes = max(1, min(int(parts[2].strip()), 30))
            rate = video_mb_per_min()
            est = rate * minutes
            if est > 40:
                fit = max(1, int(40 / rate))
                tg_send_text(chat_id, ("%d मिनट का वीडियो लगभग %d MB का बनेगा, और Telegram में %d MB से बड़ी फ़ाइल नहीं भेजी जा सकती। "
                                       "इसलिए इतना बड़ा वीडियो बनाकर भेज नहीं पाऊँगा। "
                                       "अभी %d मिनट तक का बना सकता हूँ - /video %s %d भेजिए।") % (minutes, int(est), 45, fit, topic, fit))
                return
            if not VIDEO_LOCK.acquire(blocking=False):
                tg_send_text(chat_id, "एक वीडियो पहले से बन रहा है। उसके खत्म होने का इंतज़ार कीजिए।")
                return
            try:
                tg_send_text(chat_id, "%s पर लगभग %d मिनट का वीडियो बना रहा हूँ। स्लाइड और आवाज़ बनते-बनते बताता रहूँगा। इस दौरान बॉट थोड़ा धीमा रहेगा।" % (topic, minutes))
                out, size, secs, err = build_video(chat_id, topic, minutes)
                if not out:
                    tg_send_text(chat_id, err or "वीडियो नहीं बन पाया।")
                    return
                mb = round(size / 1048576.0, 1)
                body = "वीडियो तैयार - %s, लगभग %d मिनट, %s MB, बनाने में %d सेकंड।" % (topic, minutes, mb, secs)
                tg_send_text(chat_id, body)
                if size > 45 * 1048576:
                    tg_send_text(chat_id, "फ़ाइल बड़ी है, इसलिए भेज नहीं पा रहा। छोटा वीडियो माँगिए।")
                else:
                    tg_send_video(chat_id, out, topic)
            except Exception as e:
                print("video handler error", repr(e)[:300], flush=True)
                tg_send_text(chat_id, "वीडियो बनाने में दिक्कत आई।")
            finally:
                VIDEO_LOCK.release()
            return
        if not text.startswith("/"):
            _ps = _portal_load(chat_id)
            if _ps.get("await_yes"):
                _fresh = (time.time() - float(_ps.get("yes_at") or 0) <= 600)
                _yn = low.strip(" ।.!?")
                if not _fresh:
                    _ps["await_yes"] = False
                    _portal_save(chat_id, _ps)
                    tg_send_text(chat_id, "जमा करने का सवाल पुराना हो गया, इसलिए कुछ जमा नहीं हुआ। फिर से /fill कीजिए।")
                elif _yn in ("हाँ", "हां", "हा", "haan", "ha", "yes", "ok", "ठीक है", "जमा कर दो", "जमा कर दीजिए", "जमा करो", "सबमिट कर दो"):
                    portal_submit(chat_id, confirmed=True)
                    return
                elif _yn in ("नहीं", "नही", "ना", "न", "nahi", "no", "मत करो", "मत करना", "रुको", "बंद"):
                    _ps["await_yes"] = False
                    _portal_save(chat_id, _ps)
                    tg_send_text(chat_id, "ठीक है, कुछ जमा नहीं किया। जब चाहें खुद सबमिट कर सकते हैं।")
                    return
                else:
                    _ps["await_yes"] = False
                    _portal_save(chat_id, _ps)
        if low.startswith("/login") or low.startswith("/otp") or low.startswith("/pages") or low.startswith("/fill") or low.startswith("/logout"):
            if not PORTAL_LOCK.acquire(blocking=False):
                tg_send_text(chat_id, "पोर्टल का एक काम पहले से चल रहा है। उसके खत्म होने का इंतज़ार कीजिए।")
                return
            try:
                if low.startswith("/login"):
                    arg = text.split(maxsplit=1)[1].strip().lower() if len(text.split()) > 1 else "dsssb"
                    if arg not in PORTALS:
                        tg_send_text(chat_id, "अभी DSSSB, SSC और RRB का लॉगिन है। ऐसे भेजिए: /login dsssb")
                        return
                    tg_send_text(chat_id, "%s खोल रहा हूँ..." % PORTALS[arg]["name"])
                    portal_login(chat_id, arg)
                elif low.startswith("/otp"):
                    code = text.split(maxsplit=1)[1].strip() if len(text.split()) > 1 else ""
                    if not code:
                        tg_send_text(chat_id, "OTP ऐसे भेजिए: /otp 123456")
                        return
                    portal_otp(chat_id, code)
                elif low.startswith("/pages"):
                    portal_pages(chat_id)
                elif low.startswith("/fill"):
                    num = text.split(maxsplit=1)[1].strip() if len(text.split()) > 1 else ""
                    portal_fill(chat_id, num)
                else:
                    portal_logout(chat_id)
            except Exception as e:
                print("portal handler error", repr(e)[:300], flush=True)
                tg_send_text(chat_id, "पोर्टल के काम में दिक्कत आई। थोड़ी देर बाद फिर भेजिए।")
            finally:
                PORTAL_LOCK.release()
            return
        if low.startswith("/submit"):
            _ps = _portal_load(chat_id)
            if _ps.get("await_yes") and (time.time() - float(_ps.get("yes_at") or 0) <= 600):
                portal_submit(chat_id, confirmed=True)
            else:
                tg_send_text(chat_id, "कुछ जमा नहीं किया। पहले /fill से फ़ॉर्म भरिए, सूची दिखूँगा, फिर हाँ लिखिए।")
            return
        if low.startswith("/book") or low.startswith("/pdf") or low.startswith("/continue") or low.startswith("/aage"):
            if low.startswith("/continue") or low.startswith("/aage"):
                st = _book_state(chat_id)
                if not st:
                    tg_send_text(chat_id, "कोई अधूरी किताब नहीं है। नई किताब के लिए ऐसे लिखिए: /book विषय 20")
                    return
                if not BOOK_LOCK.acquire(blocking=False):
                    tg_send_text(chat_id, "एक किताब पहले से बन रही है, उसके खत्म होने का इंतज़ार कीजिए।")
                    return
                try:
                    tg_send_text(chat_id, "ठीक है, %s आगे बढ़ा रहा हूँ - अब तक %d पेज।" % (st["topic"], int(st.get("done") or 0)))
                    book_run(chat_id, st)
                finally:
                    BOOK_LOCK.release()
                return
            rest = text.split(maxsplit=1)[1].strip() if len(text.split()) > 1 else ""
            if not rest:
                tg_send_text(chat_id, "किस विषय पर किताब चाहिए? ऐसे लिखिए: /book भारतीय संविधान 20")
                return
            bits = rest.rsplit(" ", 1)
            pages = 10
            topic = rest
            if len(bits) == 2 and bits[1].isdigit():
                pages = max(2, min(int(bits[1]), 200))
                topic = bits[0].strip()
            if not BOOK_LOCK.acquire(blocking=False):
                tg_send_text(chat_id, "एक किताब पहले से बन रही है, उसके खत्म होने का इंतज़ार कीजिए।")
                return
            try:
                st = {"topic": topic, "target": pages, "done": 0, "section": 1, "chunk_no": 0, "started": time.time()}
                _book_save_state(chat_id, st)
                tg_send_text(chat_id, "%s पर किताब बना रहा हूँ, लगभग %d पेज। हर भाग तैयार होते ही भेजता रहूँगा।" % (topic, pages))
                book_run(chat_id, st)
            finally:
                BOOK_LOCK.release()
            return
        if low.startswith("/open"):
            rest = text[5:].strip()
            if not rest:
                tg_send_text(chat_id, "कौन सा पेज खोलना है? ऐसे भेजिए: /open https://example.com")
                return
            bits = rest.split(maxsplit=1)
            open_link(chat_id, bits[0], bits[1] if len(bits) > 1 else "")
            return
        if low.startswith("/jobs"):
            tg_call("sendChatAction", {"chat_id": chat_id, "action": "typing"})
            body = jobs_answer()
            if not body:
                body = "अभी ताज़ा सूची नहीं ला पाया। थोड़ी देर बाद /jobs फिर भेजिए।"
            tg_send_text(chat_id, body)
            tg_call("sendChatAction", {"chat_id": chat_id, "action": "record_voice"})
            vp = make_voice(body)
            if vp:
                tg_send_voice(chat_id, vp)
            return
        if low.startswith("/script"):
            parts = text.split(maxsplit=1)
            topic = parts[1].strip() if len(parts) > 1 else ""
            if not topic:
                tg_send_text(chat_id, "किस विषय पर स्क्रिप्ट चाहिए? ऐसे लिखिए: /script भारतीय संविधान")
                return
            tg_call("sendChatAction", {"chat_id": chat_id, "action": "typing"})
            raw = ask_gemini(SCRIPT_PROMPT % topic, system=TG_SYSTEM)
            reply, fid, filename = make_reply(raw)
            short = (reply or "स्क्रिप्ट तैयार है।")[:250]
            tg_send_text(chat_id, short)
            if fid:
                tg_send_document(chat_id, _files[fid][0], filename)
            return
        if low.startswith("/reminders") or low.startswith("/remlist"):
            with _rem_lock:
                mine = [r for r in _reminders if r.get("chat_id") == chat_id]
            if not mine:
                tg_send_text(chat_id, "कोई याद दिलाना सेट नहीं है। ऐसे कहिए: कल सुबह 8 बजे याद दिलाना")
                return
            lines = ["आने वाले याद दिलाना:"]
            for r in sorted(mine, key=lambda x: x["when"]):
                lines.append(time.strftime("%d-%m %H:%M", time.localtime(float(r["when"]))) + " - " + r["text"])
            tg_send_text(chat_id, "\n".join(lines))
            return
        if low.startswith("/quiz"):
            topic = text.split(maxsplit=1)[1].strip() if len(text.split()) > 1 else "सामान्य ज्ञान, गणित, तर्क और अंग्रेज़ी में से कोई एक"
            tg_call("sendChatAction", {"chat_id": chat_id, "action": "typing"})
            try:
                data = json_gemini(QUIZ_PROMPT % topic)
                items = data.get("questions") or []
            except Exception as e:
                print("quiz error", repr(e)[:300], flush=True)
                items = []
            if not items:
                tg_send_text(chat_id, "अभी प्रश्न नहीं बन पाए। थोड़ी देर बाद फिर /quiz भेजिए।")
                return
            QUIZ_STATE[chat_id] = items
            body = quiz_text(items)
            tg_send_text(chat_id, body)
            tg_call("sendChatAction", {"chat_id": chat_id, "action": "record_voice"})
            vp = make_voice(body)
            if vp:
                tg_send_voice(chat_id, vp)
            return
        if low.startswith("/ans"):
            items = QUIZ_STATE.get(chat_id) or []
            if not items:
                tg_send_text(chat_id, "पहले /quiz भेजिए, फिर जवाब दीजिए।")
                return
            rest = text[4:].strip()
            picks = [int(n) for n in re.findall(r"[1-4]", rest)]
            body = grade_text(items, picks)
            tg_send_text(chat_id, body)
            tg_call("sendChatAction", {"chat_id": chat_id, "action": "record_voice"})
            vp = make_voice(body)
            if vp:
                tg_send_voice(chat_id, vp)
            if picks:
                QUIZ_STATE.pop(chat_id, None)
            return
        if low.startswith("/notes"):
            parts = text.split(maxsplit=1)
            topic = parts[1].strip() if len(parts) > 1 else ""
            if not topic:
                tg_send_text(chat_id, "किस विषय के नोट्स चाहिए? ऐसे लिखिए: /notes भारतीय संविधान")
                return
            tg_call("sendChatAction", {"chat_id": chat_id, "action": "typing"})
            if topic.lower().startswith("pdf "):
                topic = topic[4:].strip()
                try:
                    body_txt = clean_book_text(ask_gemini("विषय: %s\nइस विषय पर दस पेज के बराबर साफ़ नोट्स हिंदी में लिखिए। शीर्षक और उपशीर्षक दे सकते हैं, तारे या हैश नहीं, कोई बातचीत नहीं।" % topic, system=TG_SYSTEM))
                    p = os.path.join(_book_dir(chat_id), "notes.pdf")
                    text_to_pdf(topic, body_txt, p)
                    tg_send_pdf(chat_id, p, topic + " - नोट्स (PDF)")
                    tg_send_text(chat_id, "PDF तैयार है: " + topic)
                except Exception as e:
                    print("notes pdf error", repr(e)[:200], flush=True)
                    tg_send_text(chat_id, "PDF नहीं बन पाया, थोड़ी देर बाद फिर भेजिए।")
                return
            raw = ask_gemini(NOTES_PROMPT % topic, system=TG_SYSTEM)
            reply, fid, filename = make_reply(raw)
            short = reply[:300] if reply else "नोट्स तैयार हैं।"
            tg_send_text(chat_id, short)
            if fid:
                tg_send_document(chat_id, _files[fid][0], filename)
            else:
                tg_send_text(chat_id, "फ़ाइल नहीं बन पाई, पूरा पाठ ऊपर है।")
            tg_call("sendChatAction", {"chat_id": chat_id, "action": "record_voice"})
            vp = make_voice(short)
            if vp:
                tg_send_voice(chat_id, vp)
            return
        if low.startswith("/voice") or low.startswith("/awaaz") or text == "आवाज़ में सुनो":
            last = _last_reply.get(chat_id)
            if not last:
                tg_send_text(chat_id, "पहले कोई सवाल पूछिए, फिर उसका जवाब आवाज़ में सुन सकते हैं।")
                return
            tg_call("sendChatAction", {"chat_id": chat_id, "action": "record_voice"})
            path = make_voice(last)
            if path:
                tg_send_voice(chat_id, path)
            else:
                tg_send_text(chat_id, "माफ़ कीजिए, आवाज़ नहीं बन पाई। फिर से कोशिश कीजिए।")
            return

        if ("याद दिला" in text or "याद रख" in text or "remind" in low) and len(text) > 6:
            tg_call("sendChatAction", {"chat_id": chat_id, "action": "typing"})
            rem = parse_reminder(text)
            if rem:
                rem["chat_id"] = chat_id
                with _rem_lock:
                    _reminders.append(rem)
                    _rem_save()
                when_txt = time.strftime("%d-%m-%Y %H:%M", time.localtime(rem["when"]))
                body = "ठीक है, " + when_txt + " पर याद दिला दूँगा: " + rem["text"]
                tg_send_text(chat_id, body)
                tg_call("sendChatAction", {"chat_id": chat_id, "action": "record_voice"})
                vp = make_voice(body)
                if vp:
                    tg_send_voice(chat_id, vp)
            else:
                tg_send_text(chat_id, "समय साफ़ नहीं समझ आया। ऐसे कहिए: कल सुबह 8 बजे याद दिलाना पढ़ने के लिए")
            return

        media = None
        mime = None
        reply_as_voice = bool(msg.get("voice") or msg.get("audio"))
        if msg.get("voice") or msg.get("audio"):
            f = msg.get("voice") or msg.get("audio")
            media = tg_download(f.get("file_id"))
            mime = (f.get("mime_type") or "audio/ogg").split(";")[0]
            if not text:
                text = "यह आवाज़ संदेश सुनकर उसका हिंदी में जवाब दीजिए।"
        elif msg.get("photo") or (msg.get("document") and str(msg["document"].get("mime_type") or "").startswith("image/")):
            if msg.get("photo"):
                f = msg["photo"][-1]
                mime = "image/jpeg"
            else:
                f = msg["document"]
                mime = str(f.get("mime_type") or "image/jpeg")
            media = tg_download(f.get("file_id"))
            caption = (msg.get("caption") or "").strip()
            if media:
                ptext, ppath, pkind = photo_tools(chat_id, media, caption)
                if ptext:
                    tg_send_text(chat_id, ptext)
                    if ppath and os.path.exists(ppath):
                        try:
                            if pkind == "pdf":
                                with open(ppath, "rb") as fh:
                                    tg_call("sendDocument", {"chat_id": chat_id, "caption": "फ़ाइल तैयार"},
                                            files={"document": (os.path.basename(ppath), fh, "application/pdf")}, timeout=300)
                            else:
                                with open(ppath, "rb") as fh:
                                    tg_call("sendPhoto", {"chat_id": chat_id, "caption": "फ़ोटो तैयार"},
                                            files={"photo": (os.path.basename(ppath), fh, "image/jpeg")}, timeout=300)
                        except Exception as e:
                            print("photo send error", repr(e)[:200], flush=True)
                    tg_call("sendChatAction", {"chat_id": chat_id, "action": "record_voice"})
                    vp = make_voice(ptext)
                    if vp:
                        tg_send_voice(chat_id, vp)
                    return
            if caption and not text:
                text = caption
            if not text:
                text = "इस तस्वीर में जो लिखा है उसे पढ़कर बताइए और जवाब दीजिए।"
        elif msg.get("document"):
            doc = msg["document"]
            m = (doc.get("mime_type") or "").split(";")[0]
            if m == "application/pdf":
                media = tg_download(doc.get("file_id"))
                cap = (msg.get("caption") or "").strip()
                if not cap or cap.lower().startswith("/pdf") or cap in ("audio", "आवाज़", "deep", "deepdive"):
                    pdf_work(chat_id, media, doc.get("file_name"))
                    return
                mime = m
                if not text:
                    text = "इस PDF की सामग्री पढ़कर जवाब दीजिए।"
            else:
                tg_send_text(chat_id, "अभी सिर्फ़ PDF फ़ाइल पढ़ सकता हूँ। फ़ोटो, आवाज़ या सवाल भेजिए।")
                return

        if not text:
            tg_send_text(chat_id, "कुछ लिखिए या आवाज़ भेजिए, मैं जवाब दूँगा।")
            return

        if low.startswith("/pdfdeep") or low.startswith("/pdfdive"):
            pdf_deepdive(chat_id)
            return
        _url_m = re.search(r"https?://[^\s]+", text or "")
        if _url_m and not msg.get("voice") and not msg.get("audio") and not (msg.get("document") or msg.get("photo")):
            _u = _url_m.group(0)
            _q = (text.replace(_u, "") or "").strip()
            open_link(chat_id, _u, _q)
            return
        if low.startswith("/news") or low.startswith("/ca") or low.startswith("/currentaffairs"):
            tg_call("sendChatAction", {"chat_id": chat_id, "action": "typing"})
            txt = daily_ca()
            if not txt:
                tg_send_text(chat_id, "आज का करेंट अफेयर्स अभी नहीं बन पाया - थोड़ी देर बाद /news लिखिए।")
                return
            tg_send_text(chat_id, "आज का करेंट अफेयर्स\n\n" + txt)
            with _lock:
                _last_reply[chat_id] = txt
            return
        if low.startswith("/live") or low.startswith("/aaj") or text.startswith("ताज़ा जानकारी"):
            q = re.sub(r"^(/live|/aaj|ताज़ा जानकारी)", "", text, flags=re.I).strip(" :,-")
            if not q:
                tg_send_text(chat_id, "क्या पूछना है? ऐसे लिखिए: /live आज की सरकारी नौकरी कौन सी है")
                return
            if not live:
                tg_send_text(chat_id, "ताज़ा खोज अभी उपलब्ध नहीं है।")
                return
            tg_call("sendChatAction", {"chat_id": chat_id, "action": "typing"})
            res = live.answer([c for c, _ in _clients()], LIVE_MODELS, q, want_news=True)
            body = live.format_reply(res)
            print("live reply", res.get("ok"), res.get("model"), flush=True)
            tg_send_text(chat_id, body)
            tg_call("sendChatAction", {"chat_id": chat_id, "action": "record_voice"})
            vp = make_voice(body)
            if vp:
                tg_send_voice(chat_id, vp)
            with _lock:
                _last_reply[chat_id] = body
                h = _sessions.setdefault(chat_id, [])
                h.append({"role": "user", "text": q[:2000]})
                h.append({"role": "model", "text": body[:4000]})
                del h[:-10]
            return

        if low.startswith("/syllabus") or low.startswith("/sillabus") or text.startswith("सिलेबस"):
            if not upsc:
                tg_send_text(chat_id, "सिलेबस अभी लोड नहीं है।")
                return
            q = re.sub(r"^(/syllabus|/sillabus|सिलेबस)", "", text, flags=re.I).strip(" :,-")
            if not q:
                tg_send_text(chat_id, upsc.overview())
                return
            if q.lower() in ("कवर", "cover", "कहाँ है", "kahan hai", "बाकी", "left"):
                tg_call("sendChatAction", {"chat_id": chat_id, "action": "typing"})
                tg_send_text(chat_id, upsc.coverage_text())
                return
            tg_call("sendChatAction", {"chat_id": chat_id, "action": "typing"})
            hits = upsc.search(q, 4)
            if not hits:
                tg_send_text(chat_id, "यह टॉपिक UPSC सिविल सेवा सिलेबस में सीधा नहीं मिला। /syllabus से पूरा सिलेबस देखिए।")
                return
            lines = ["यह सिलेबस में है:"]
            for t in hits:
                lines.append("- " + (t.get("paper") or "") + "\n  " + (t.get("hi") or ""))
            lines.append("आधिकारिक अंग्रेज़ी पाठ: " + (hits[0].get("en") or "")[:300])
            tg_send_text(chat_id, "\n".join(lines))
            return

        if low.startswith("/kitab") or low.startswith("/khoj") or text.startswith("किताब में खोज"):
            q = re.sub(r"^(/kitab|/khoj|किताब में खोज)", "", text, flags=re.I).strip(" :,-")
            if not q:
                tg_send_text(chat_id, kitab_help())
                return
            tg_call("sendChatAction", {"chat_id": chat_id, "action": "typing"})
            hits = kb_lookup(q)
            if not hits:
                tg_send_text(chat_id, "आपकी किताबों और नोट्स में यह नहीं मिला। दूसरे शब्दों में फिर भेजिए, या /kitab से देखिए कि क्या-क्या मौजूद है।")
                return
            lines = ["आपकी अपनी सामग्री में यह मिला:"]
            for i, h in enumerate(hits, 1):
                snippet = re.sub(r"\s+", " ", h.get("text") or "").strip()[:230]
                lines.append("%d. %s\n%s" % (i, study_kb.label(h), snippet))
            lines.append("पूरा जवाब चाहिए तो वही सवाल बिना /kitab के भेजिए।")
            tg_send_text(chat_id, "\n\n".join(lines))
            return

        if dil and media is None and not text.startswith("/") and dil_state(chat_id)["on"]:
            dil_reply(chat_id, text)
            return

        tg_call("sendChatAction", {"chat_id": chat_id, "action": "typing"})
        quick = None
        try:
            if media is None:
                quick = maths.engine(text, strong_only=True)
        except Exception as e:
            print("maths auto error", repr(e)[:200], flush=True)
        if quick:
            body = maths_text(quick["text"])
            tg_send_text(chat_id, body)
            tg_call("sendChatAction", {"chat_id": chat_id, "action": "record_voice"})
            vp = make_voice(body, limit=1500)
            if vp:
                tg_send_voice(chat_id, vp)
            with _lock:
                _last_reply[chat_id] = body
                h = _sessions.setdefault(chat_id, [])
                h.append({"role": "user", "text": text[:2000]})
                h.append({"role": "model", "text": body[:4000]})
                del h[:-10]
            return
        tg_call("sendChatAction", {"chat_id": chat_id, "action": "typing"})
        with _lock:
            history = list(_sessions.get(chat_id, []))
        kb_query = text
        if media and mime and mime.startswith("audio"):
            try:
                heard = ask_gemini("इस आवाज़ में जो सवाल पूछा गया है उसे हिंदी में लिखिए। सिर्फ़ सवाल लिखिए, कुछ और नहीं।", None, media, mime,
                                   system="आप सुनकर लिखने वाले टूल हैं। जो सुना है वही शब्द लिखिए।")
                heard = clean_text(heard or "")
                if len(heard) > 5:
                    kb_query = heard[:400]
            except Exception as e:
                print("kb voice transcribe error", repr(e)[:200], flush=True)
        if not media and live and live.is_current_question(kb_query):
            res = live.answer([c for c, _ in _clients()], LIVE_MODELS, kb_query, want_news=True)
            body = live.format_reply(res)
            print("live reply", res.get("ok"), res.get("model"), flush=True)
            tg_send_text(chat_id, body)
            tg_call("sendChatAction", {"chat_id": chat_id, "action": "record_voice"})
            vp = make_voice(body)
            if vp:
                tg_send_voice(chat_id, vp)
            with _lock:
                _last_reply[chat_id] = body
                h = _sessions.setdefault(chat_id, [])
                h.append({"role": "user", "text": text[:2000]})
                h.append({"role": "model", "text": body[:4000]})
                del h[:-10]
            return
        prompt, kb_hits = kb_prompt(text, kb_query) if not (media and mime and not mime.startswith("audio")) else (text, [])
        if not media and live and not kb_hits:
            try:
                res = live.answer([c for c, _ in _clients()], LIVE_MODELS, kb_query)
                if res.get("ok"):
                    body = live.format_reply(res)
                    print("live reply", res.get("ok"), res.get("model"), flush=True)
                    tg_send_text(chat_id, body)
                    tg_call("sendChatAction", {"chat_id": chat_id, "action": "record_voice"})
                    vp = make_voice(body)
                    if vp:
                        tg_send_voice(chat_id, vp)
                    with _lock:
                        _last_reply[chat_id] = body
                        h = _sessions.setdefault(chat_id, [])
                        h.append({"role": "user", "text": text[:2000]})
                        h.append({"role": "model", "text": body[:4000]})
                        del h[:-10]
                    return
            except Exception as e:
                print("web answer error", repr(e)[:200], flush=True)
        _tone = TONE_STATE.get(chat_id, "")
        raw = ask_gemini(prompt, history, media, mime, system=TG_SYSTEM + TONE_PROMPT.get(_tone, "") + gender_prompt(chat_id), lite=True)
        reply, fid, filename = make_reply(raw)
        if live and kb_hits and reply and any(w in reply[:300] for w in ("किताब में नहीं मिला", "अंशों में नहीं", "अंशों में इसका", "अंशों में इस सवाल")):
            try:
                res = live.answer([c for c, _ in _clients()], LIVE_MODELS, kb_query)
                if res.get("ok"):
                    reply = live.format_reply(res)
                    fid = None
                    filename = None
                    print("book miss, answered from web", res.get("model"), flush=True)
            except Exception as e:
                print("web fallback error", repr(e)[:200], flush=True)
        if not reply:
            reply = "माफ़ कीजिए, जवाब नहीं बन पाया। फिर से पूछिए।"
        tg_send_text(chat_id, reply)
        tg_call("sendChatAction", {"chat_id": chat_id, "action": "record_voice"})
        vpath = make_voice(reply)
        if vpath:
            tg_send_voice(chat_id, vpath)
        if fid:
            tg_send_document(chat_id, _files[fid][0], filename)
        with _lock:
            h = _sessions.setdefault(chat_id, [])
            h.append({"role": "user", "text": text[:2000]})
            h.append({"role": "model", "text": reply[:4000]})
            del h[:-10]
            _last_reply[chat_id] = reply
    except Exception as e:
        print("tg handle error", repr(e)[:400], flush=True)
        try:
            tg_send_text(chat_id, "माफ़ कीजिए, अभी जवाब नहीं बन पाया। थोड़ी देर बाद फिर भेजिए।")
        except Exception:
            pass


@app.route("/health", methods=["GET"])
def health():
    kb_n = -1
    if study_kb:
        try:
            kb_n = int(study_kb.stats().get("chunks") or 0)
        except Exception:
            kb_n = -1
    syl_n = len(upsc.all_topics()) if upsc else 0
    rss = 0
    try:
        with open("/proc/self/status") as fh:
            for line in fh:
                if line.startswith("VmRSS:"):
                    rss = int(line.split()[1]) // 1024
                    break
    except Exception:
        rss = 0
    return "ok maths-1 deep-%d kb-%d syl-%d dil-%d awz-%d rss-%dmb" % (1 if deepdive else 0, kb_n, syl_n,
                                                                      1 if dil else 0, len(VOICE_OPTIONS), rss), 200


@app.route("/tg/<secret>", methods=["POST"])
def tg_webhook(secret):
    if not TELEGRAM_TOKEN:
        return jsonify({"status": "parked"}), 200
    if not TG_SECRET or not hmac.compare_digest(secret, TG_SECRET):
        abort(404)
    hdr = request.headers.get("X-Telegram-Bot-Api-Secret-Token", "")
    if hdr and not hmac.compare_digest(hdr, TG_SECRET):
        abort(403)
    update = request.get_json(silent=True) or {}
    uid = update.get("update_id")
    with _lock:
        if uid is not None:
            if uid in _tg_seen:
                return jsonify({"ok": True})
            _tg_seen[uid] = 1
            while len(_tg_seen) > 800:
                _tg_seen.popitem(last=False)
    threading.Thread(target=tg_handle, args=(update,), daemon=True).start()
    return jsonify({"ok": True})


@app.route("/tg/<secret>/selftest", methods=["GET"])
def tg_selftest(secret):
    if not TG_SECRET or not hmac.compare_digest(secret, TG_SECRET):
        abort(404)
    if request.args.get("form"):
        return jsonify({"form_text": FORM_TEXT})
    demo = request.args.get("demo")
    if demo == "quiz":
        d = json_gemini(QUIZ_PROMPT % "सामान्य ज्ञान")
        items = d.get("questions") or []
        return jsonify({"n": len(items), "text": quiz_text(items)})
    if demo == "notes":
        raw = ask_gemini(NOTES_PROMPT % "भारतीय संविधान", system=TG_SYSTEM)
        reply, fid, filename = make_reply(raw)
        return jsonify({"ok": bool(fid), "file": filename, "reply": (reply or "")[:300]})
    if demo == "jobs":
        return jsonify({"text": (jobs_answer() or "")[:900]})
    if demo == "script":
        raw = ask_gemini(SCRIPT_PROMPT % "भारतीय संविधान", system=TG_SYSTEM)
        reply, fid, filename = make_reply(raw)
        return jsonify({"ok": bool(fid), "file": filename, "reply": (reply or "")[:300]})
    if demo == "browser":
        out = {"import": False, "launch": False}
        try:
            from playwright.sync_api import sync_playwright
            out["import"] = True
        except Exception as e:
            out["import_err"] = repr(e)[:250]
            return jsonify(out)
        try:
            import resource
            t0 = time.time()
            with sync_playwright() as p:
                b = p.chromium.launch(headless=True, args=["--no-sandbox", "--disable-dev-shm-usage",
                                                          "--disable-gpu", "--no-zygote", "--single-process"])
                pg = b.new_page()
                pg.goto("https://example.com", timeout=60000)
                out["title"] = pg.title()
                out["text"] = (pg.inner_text("body") or "")[:160]
                b.close()
            out["launch"] = True
            out["seconds"] = round(time.time() - t0, 1)
            out["peak_rss_mb"] = round(resource.getrusage(resource.RUSAGE_SELF).ru_maxrss / 1024, 1)
        except Exception as e:
            out["launch_err"] = repr(e)[:400]
        try:
            cg = {}
            for p in ("/sys/fs/cgroup/memory.max", "/sys/fs/cgroup/memory.current",
                      "/sys/fs/cgroup/memory/memory.limit_in_bytes",
                      "/sys/fs/cgroup/memory/memory.usage_in_bytes",
                      "/sys/fs/cgroup/cpu.max"):
                try:
                    with open(p) as f:
                        cg[p.split("/")[-1]] = f.read().strip()
                except Exception:
                    pass
            out["cgroup"] = cg
            out["cpus"] = os.cpu_count()
        except Exception:
            pass
        if request.args.get("heavy"):
            try:
                t0 = time.time()
                with sync_playwright() as p:
                    b = p.chromium.launch(headless=True, args=["--no-sandbox", "--disable-dev-shm-usage",
                                                              "--disable-gpu", "--no-zygote", "--single-process"])
                    pg = b.new_page()
                    pg.goto("https://www.freejobalert.com/", timeout=60000)
                    out["heavy_title"] = pg.title()
                    out["heavy_len"] = len(pg.inner_text("body") or "")
                    try:
                        with open("/sys/fs/cgroup/memory.current") as f:
                            out["mem_while_open_mb"] = round(int(f.read().strip()) / 1048576, 1)
                    except Exception:
                        pass
                    b.close()
                out["heavy_seconds"] = round(time.time() - t0, 1)
            except Exception as e:
                out["heavy_err"] = repr(e)[:400]
        return jsonify(out)
    if demo == "maths":
        q = request.args.get("q") or "500 का 20 प्रतिशत कितना है"
        try:
            res = maths.answer(q, ask=ask_gemini, system=MATHS_SYSTEM,
                               check_system=MATHS_CHECK, check_sys=MATHS_SYSTEM)
            if not res:
                return jsonify({"q": q, "ok": False})
            body = maths_text(res["text"])
            out = {"q": q, "ok": True, "topic": res.get("topic"), "source": res.get("source"),
                   "final": res.get("final"), "chars": len(body), "text": body}
            if request.args.get("voice"):
                t0 = time.time()
                vp = make_voice(body, limit=1500)
                out["voice_ok"] = bool(vp)
                out["voice_bytes"] = os.path.getsize(vp) if vp else 0
                out["voice_seconds"] = round(time.time() - t0, 1)
                out["tts_diag"] = dict(_diag)
                if vp:
                    try:
                        os.remove(vp)
                    except OSError:
                        pass
            return jsonify(out)
        except Exception as e:
            return jsonify({"q": q, "error": repr(e)[:300]})
    if demo == "deepdive":
        q = request.args.get("q") or "भारतीय संविधान"
        lim = max(1, min(int(request.args.get("sections") or 3), 10))
        t0 = time.time()
        level = deepdive.level_hint(q)
        hits, block = deep_kb(q)
        try:
            titles = deepdive.plan(q, deep_ask, block, level)
            plan_seconds = round(time.time() - t0, 1)
            titles = titles[:lim]
            out_parts = []
            for i, t in enumerate(titles, 1):
                b = deepdive.section(q, t, i, len(titles), titles, deep_ask, block, level)
                out_parts.append({"title": t, "chars": len(b), "words": deepdive.word_count(b), "text": b})
            res = {"q": q, "level": level, "plan": titles, "plan_seconds": plan_seconds,
                   "sections": out_parts, "total_words": sum(p["words"] for p in out_parts),
                   "seconds": round(time.time() - t0, 1),
                   "kb_hits": [study_kb.label(h) for h in hits[:5]] if hits else []}
            if request.args.get("voice"):
                vt = out_parts[0]["text"] if out_parts else ""
                tv = time.time()
                vp = make_voice(vt, limit=1500)
                res["voice_ok"] = bool(vp)
                res["voice_bytes"] = os.path.getsize(vp) if vp else 0
                res["voice_seconds"] = round(time.time() - tv, 1)
                if vp:
                    os.remove(vp)
            return jsonify(res)
        except Exception as e:
            return jsonify({"q": q, "error": repr(e)[:400]})
    if demo == "aawaz":
        out = {"options": [{"pick": k, "voice": n, "label": lbl} for k, n, lbl in VOICE_OPTIONS],
               "default": VOICE_DEFAULT, "dil_default": VOICE_DIL, "picked": dict(VOICE_PICK),
               "current": picked_voice(), "probe": {}}
        if request.args.get("probe"):
            for key, name, _lbl in VOICE_OPTIONS:
                t0 = time.time()
                p = gemini_tts_wav("नमस्ते आज़ाद। यह आवाज़ जाँच है।", name)
                out["probe"][name] = {"ok": bool(p), "bytes": os.path.getsize(p) if p else 0,
                                      "seconds": round(time.time() - t0, 1)}
                if p:
                    os.remove(p)
            out["diag"] = dict(_diag)
        return jsonify(out)
    if demo == "dil":
        q = request.args.get("q") or "नमस्ते, कैसे हो?"
        try:
            t0 = time.time()
            ans = dil.answer(q, [], ask=ask_gemini) if dil else ""
            out = {"q": q, "answer": ans, "chars": len(ans), "seconds": round(time.time() - t0, 1),
                   "bot_said": any(w in ans.lower() for w in dil.BOT_WORDS) if dil else False,
                   "sex_guard": bool(dil.SEX_Q.search(q)) if dil else False,
                   "real_q": bool(dil.REAL_Q.search(q)) if dil else False,
                   "meet_q": bool(dil.MEET_Q.search(q)) if dil else False}
            if request.args.get("voice"):
                t1 = time.time()
                vp = make_voice(ans, limit=900, voice=voice_name(request.args.get("pick")) if request.args.get("pick") else None)
                out["voice_ok"] = bool(vp)
                out["voice_engine"] = VOICE_LOG[-1] if VOICE_LOG else ""
                out["voice_seconds"] = round(time.time() - t1, 1)
                if vp:
                    os.remove(vp)
            return jsonify(out)
        except Exception as e:
            return jsonify({"q": q, "error": repr(e)[:300]})
    if demo == "seedha":
        q = request.args.get("q") or "आज पढ़ाई छोड़ दूँ?"
        try:
            t0 = time.time()
            ans = seedha_answer(q)
            out = {"q": q, "answer": ans, "chars": len(ans), "seconds": round(time.time() - t0, 1),
                   "banned_hit": bool(SEEDHA_BAN.search(ans))}
            if request.args.get("voice"):
                vp = make_voice(ans)
                out["voice_ok"] = bool(vp)
                out["voice_engine"] = VOICE_LOG[-1] if VOICE_LOG else ""
                if vp:
                    os.remove(vp)
            return jsonify(out)
        except Exception as e:
            return jsonify({"q": q, "error": repr(e)[:300]})
    if demo == "deepdivejob":
        # पूरा डीप डाइव पीछे चलाकर जाँचने के लिए: start=1 से शुरू, status=1 से हाल
        if request.args.get("start"):
            q = request.args.get("q") or "भारतीय संविधान"
            voice = bool(request.args.get("voice"))

            def _run():
                DEEP_JOB.clear()
                DEEP_JOB.update({"state": "running", "q": q, "t0": time.time(), "sent": []})
                try:
                    orig = tg_send_text

                    def spy(cid, text, kb=True):
                        DEEP_JOB["sent"].append({"chars": len(text or ""), "head": (text or "")[:60]})
                        DEEP_JOB["parts_done"] = sum(1 for x in DEEP_JOB["sent"] if (x.get("head") or "").startswith("भाग "))
                        return None
                    globals()["tg_send_text"] = spy
                    try:
                        deep_dive(0, q)
                    finally:
                        globals()["tg_send_text"] = orig
                    st = DEEP_STATE.get(0) or {}
                    out = {"parts": len(st.get("parts") or []), "words": deepdive.word_count(st.get("text") or ""),
                           "seconds": round(time.time() - DEEP_JOB["t0"], 1)}
                    if voice and st.get("parts"):
                        tv = time.time()
                        texts = [p["title"] + "\n\n" + p["text"] for p in st["parts"]]
                        chunks = []
                        for t in texts:
                            chunks.extend(deepdive.voice_chunks(t, 1500))
                        oggs = []
                        for c in chunks:
                            p = make_voice(c, limit=len(c) + 20)
                            if p:
                                oggs.append(p)
                        out["voice_chunks"] = len(chunks)
                        out["voice_files"] = len(oggs)
                        out["voice_seconds"] = round(time.time() - tv, 1)
                        joined = concat_audio(oggs)
                        out["joined_bytes"] = os.path.getsize(joined) if joined else 0
                        out["joined_ok"] = bool(joined) and os.path.getsize(joined) <= 45 * 1048576
                    DEEP_JOB.update({"state": "done", "result": out})
                except Exception as e:
                    DEEP_JOB.update({"state": "error", "err": repr(e)[:300]})
            DEEP_JOB.clear()
            threading.Thread(target=_run, daemon=True).start()
            return jsonify({"started": True, "q": q, "voice": voice})
        return jsonify({k: v for k, v in DEEP_JOB.items() if k != "t0"})
    if demo == "samjhao":
        q = request.args.get("q") or "दो सौ चौरासी को चार से भाग दो"
        try:
            ans = ask_gemini(q, system=SAMJHAO_SYSTEM)
            return jsonify({"q": q, "answer": ans, "chars": len(ans or "")})
        except Exception as e:
            return jsonify({"error": repr(e)[:300]})
    if demo == "videostart":
        mins = float(request.args.get("min") or 2)
        topic = request.args.get("topic") or "भारतीय संविधान"

        def _run():
            VIDEO_JOB.clear()
            VIDEO_JOB["state"] = "running"
            t0 = time.time()
            try:
                out, size, secs, err = build_video(0, topic, mins, out_name="demo.mp4")
                VIDEO_JOB.update({"state": "done", "ok": bool(out), "err": err, "encode_seconds": secs,
                                  "total_seconds": round(time.time() - t0, 1), "bytes": size,
                                  "mb": round(size / 1048576.0, 2)})
            except Exception as e:
                VIDEO_JOB.update({"state": "error", "err": repr(e)[:300]})
        threading.Thread(target=_run, daemon=True).start()
        return jsonify({"started": True, "min": mins})
    if demo == "videostatus":
        return jsonify(VIDEO_JOB)
    if demo == "video":
        mins = float(request.args.get("min") or 2)
        topic = request.args.get("topic") or "भारतीय संविधान"
        t0 = time.time()
        try:
            out, size, secs, err = build_video(0, topic, mins, out_name="demo.mp4")
            return jsonify({"ok": bool(out), "err": err, "encode_seconds": secs,
                            "total_seconds": round(time.time() - t0, 1), "bytes": size,
                            "mb": round(size / 1048576.0, 2)})
        except Exception as e:
            return jsonify({"error": repr(e)[:400]})
    if demo == "videofile":
        p = os.path.join(_video_dir(0), "demo.mp4")
        if os.path.exists(p):
            return send_file(p, mimetype="video/mp4", as_attachment=False, download_name="demo.mp4")
        return jsonify({"error": "no video yet"}), 404
    if demo == "fields":
        url = request.args.get("url") or "https://dsssbonline.nic.in/"
        try:
            from playwright.sync_api import sync_playwright
            with sync_playwright() as pw:
                b = _launch_browser(pw)
                try:
                    pg = b.new_page()
                    pg.goto(url, timeout=60000)
                    pg.wait_for_timeout(2000)
                    rows = []
                    for el in pg.query_selector_all("input, select, textarea, img"):
                        try:
                            tag = el.evaluate("e => e.tagName.toLowerCase()")
                            rows.append({"tag": tag, "type": el.get_attribute("type"),
                                         "name": el.get_attribute("name"), "id": el.get_attribute("id"),
                                         "label": _label_for(pg, el)[:60],
                                         "src": (el.get_attribute("src") or "")[:80] if tag == "img" else None})
                        except Exception:
                            continue
                    return jsonify({"url": pg.url, "title": pg.title(), "captcha": _has_captcha(pg),
                                    "count": len(rows), "fields": rows[:60]})
                finally:
                    try:
                        b.close()
                    except Exception:
                        pass
        except Exception as e:
            return jsonify({"error": repr(e)[:300]})
    if demo == "pdf":
        topic = request.args.get("topic") or "भारतीय संविधान"
        pages = int(request.args.get("pages") or 1)
        try:
            parts = []
            for i in range(pages):
                parts.append(ask_gemini("विषय: %s\nभाग %d। इस भाग की सामग्री सरल हिंदी में लिखिए, लगभग 250 शब्द। शीर्षक दे सकते हैं, तारे नहीं।" % (topic, i + 1), system=TG_SYSTEM))
            body_txt = clean_book_text("\n\n".join(parts))
            p = os.path.join(_book_dir(0), "demo.pdf")
            text_to_pdf(topic, body_txt, p)
            return jsonify({"pages": pdf_pages(p), "bytes": os.path.getsize(p), "chars": len(body_txt),
                            "text": body_txt[:200]})
        except Exception as e:
            return jsonify({"error": repr(e)[:400]})
    if demo == "pdffile":
        p = os.path.join(_book_dir(0), "demo.pdf")
        if os.path.exists(p):
            return send_file(p, mimetype="application/pdf", as_attachment=False, download_name="demo.pdf")
        return jsonify({"error": "no pdf yet"}), 404
    if demo == "open":
        url = request.args.get("url") or "https://example.com"
        try:
            res = _browser_read(url)
            return jsonify({"login": res.get("login"), "title": res.get("title"),
                            "chars": len(res.get("text") or ""), "url": res.get("url")})
        except Exception as e:
            return jsonify({"error": repr(e)[:300]})
    if demo == "remind":
        return jsonify({"parsed": parse_reminder("कल सुबह 8 बजे याद दिलाना पढ़ने के लिए")})
    t0 = time.time()
    _diag.clear()
    p = make_voice("यह जाँच है। भारत की राजधानी नई दिल्ली है।")
    size = os.path.getsize(p) if p else 0
    try:
        ff = _ffmpeg()
        _diag["ffmpeg_bin"] = ff
    except Exception as e:
        _diag["ffmpeg_bin_exc"] = repr(e)[:200]
    return jsonify({"voice_ok": bool(p), "bytes": size, "seconds": round(time.time() - t0, 1),
                    "diag": dict(_diag), "gemini_key_set": bool(GEMINI_KEY), "tts_model": TTS_MODEL})


@app.route("/tg/<secret>/status", methods=["GET"])
def tg_status(secret):
    if not TG_SECRET or not hmac.compare_digest(secret, TG_SECRET):
        abort(404)
    info = tg_call("getMe", {}) or {}
    return jsonify({
        "bot": (info.get("result") or {}).get("username"),
        "token_set": bool(TELEGRAM_TOKEN),
        "gemini_key_set": bool(GEMINI_KEY),
        "model": _model_ok["name"],
        "tts_model": TTS_MODEL,
        "chats": len(_sessions),
        "form": bool(FORM_TEXT),
        "version": "tg-2",
        "kb": (study_kb.stats() if study_kb else None),
    })


_rem_load()
_form_load()
threading.Thread(target=_rem_loop, daemon=True).start()


# ---------------- second bot: general assistant (grokbot) ----------------
try:
    import grokbot
except Exception as _e:
    grokbot = None
    print("grokbot import failed", repr(_e)[:200], flush=True)

if grokbot is not None:
    @app.route("/grok/<secret>", methods=["POST"])
    def grok_webhook(secret):
        if not grokbot.TOKEN:
            return jsonify({"status": "no token"}), 200
        if not grokbot.SECRET or not hmac.compare_digest(secret, grokbot.SECRET):
            abort(404)
        hdr = request.headers.get("X-Telegram-Bot-Api-Secret-Token", "")
        if hdr and not hmac.compare_digest(hdr, grokbot.SECRET):
            abort(403)
        upd = request.get_json(silent=True) or {}
        threading.Thread(target=grokbot.handle, args=(upd,), daemon=True).start()
        return jsonify({"ok": True})

    @app.route("/grok/<secret>/status", methods=["GET"])
    def grok_status(secret):
        if not grokbot.SECRET or not hmac.compare_digest(secret, grokbot.SECRET):
            abort(404)
        info = grokbot.tg("getMe", {}) or {}
        return jsonify({"bot": (info.get("result") or {}).get("username"),
                        "token_set": bool(grokbot.TOKEN), "version": "grok-1"})


if __name__ == "__main__":
    app.run(host="0.0.0.0", port=int(os.environ.get("PORT", 7860)))
