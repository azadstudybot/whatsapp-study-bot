import base64
import datetime
import hmac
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

app = Flask(__name__)
app.config["MAX_CONTENT_LENGTH"] = 19 * 1024 * 1024

MODEL = os.environ.get("GEMINI_MODEL", "gemini-3.5-flash")
MODEL_CANDIDATES = [MODEL, "gemini-3.5-flash", "gemini-2.5-flash"]
_model_ok = {"name": MODEL}
client = genai.Client(api_key=os.environ["GEMINI_API_KEY"])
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


def _model_order():
    order = [_model_ok["name"]] + [m for m in MODEL_CANDIDATES if m != _model_ok["name"]]
    for extra in ("gemini-3.5-flash", "gemini-2.5-flash", "gemini-flash-latest"):
        if extra not in order:
            order.append(extra)
    return order


def ask_gemini(prompt, history=None, media_bytes=None, mime_type=None, system=None):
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
    for model in _model_order():
        try:
            response = client.models.generate_content(
                model=model,
                contents=contents,
                config=types.GenerateContentConfig(system_instruction=system or SYSTEM_INSTRUCTION),
            )
            _model_ok["name"] = model
            return response.text or ""
        except Exception as e:
            last_err = e
            print("ask_gemini fallback:", model, repr(e)[:160], flush=True)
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
        raw = ask_gemini(text, history, media_bytes, mime)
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
        reply, fid, filename = make_reply(ask_gemini(text, None, media_bytes, mime))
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


WELCOME = """नमस्ते आज़ाद! मैं आपका स्टडी बॉट हूँ।

आप मुझसे कुछ भी पूछ सकते हैं - पढ़ाई, सामान्य ज्ञान, गणित, तर्क, अंग्रेज़ी, या रोज़मर्रा की बातें।

लिखकर भेजिए, या माइक दबाकर आवाज़ में बोलिए। जवाब आवाज़ में सुनने के लिए नीचे "आवाज़ में सुनो" दबाइए।

जो चाहें टाइप कीजिए:
/form - फ़ॉर्म के लिए आपकी जानकारी
/quiz - अभ्यास के 5 सवाल
/notes विषय - नोट्स की Word फ़ाइल
/jobs - ताज़ा सरकारी भर्तियाँ
/open लिंक - पेज पढ़कर जवाब
/pdf विषय - छोटा PDF
/book विषय 100 - बड़ी किताब
/continue - अधूरी किताब आगे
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
13. /form - किसी भी फ़ॉर्म के लिए आपकी पूरी जानकारी एक-एक लाइन में।
    /form dsssb या /form ssc या /form rrb - उस पोर्टल के कदम और हर कदम पर चाहिए दस्तावेज़।
   असली फ़ॉर्म भरना - किसी पोर्टल में लॉगिन करके भरना - अभी नहीं है। वह आगे आएगा।

सीधे कमांड:
/start - शुरुआत
/help - यह मदद
/voice - पिछला जवाब आवाज़ में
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


def gemini_tts_wav(text):
    """Gemini TTS -> 24 kHz mono WAV. Returns path or None."""
    url = ("https://generativelanguage.googleapis.com/v1beta/models/" + TTS_MODEL +
           ":generateContent?key=" + GEMINI_KEY)
    body = {
        "contents": [{"parts": [{"text": text}]}],
        "generationConfig": {
            "responseModalities": ["AUDIO"],
            "speechConfig": {"voiceConfig": {"prebuiltVoiceConfig": {"voiceName": TTS_VOICE}}},
        },
    }
    try:
        r = requests.post(url, json=body, timeout=120)
        if r.status_code != 200:
            _diag["tts_http"] = "%s %s" % (r.status_code, r.text[:300])
            print("tts http", r.status_code, r.text[:300], flush=True)
            return None
        part = r.json()["candidates"][0]["content"]["parts"][0]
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


def make_voice(text):
    clean = re.sub(r"\[[^\]]*\]", " ", text or "")
    clean = re.sub(r"[*#`_|<>{}~^\\]", " ", clean)
    clean = re.sub(r"https?://\S+", " ", clean)
    clean = re.sub(r"\s+", " ", clean).strip()[:700]
    if not clean:
        return None
    src = gemini_tts_wav(clean)
    if not src:
        src = gtts_mp3(clean)
    if not src:
        return None
    return to_ogg(src)


def tg_send_voice(chat_id, ogg_path):
    try:
        with open(ogg_path, "rb") as f:
            tg_call("sendVoice", {"chat_id": chat_id, "caption": ""},
                    files={"voice": ("jawab.ogg", f, "audio/ogg")}, timeout=180)
    except Exception as e:
        print("tg voice error", repr(e)[:200], flush=True)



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

सरल हिंदी में चार छोटे वाक्यों में जवाब दीजिए। अगर पेज में ज़रूरी तारीखें, रकम या आवेदन की बातें हों तो वे ज़रूर बताइए। कोई तारा या हैश नहीं।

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
            ans = ask_gemini(OPEN_PROMPT % (res.get("title", ""), res.get("url", url), q, text), system=TG_SYSTEM)
        except Exception as e:
            print("open summarize error", repr(e)[:200], flush=True)
            ans = ""
        body = (ans or "").strip() or "पेज खुला, पर जवाब नहीं बन पाया।"
        body = body + "\n\nलिंक: " + res.get("url", url)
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


def tg_handle(update):
    try:
        msg = update.get("message") or update.get("edited_message")
        if not msg:
            return
        chat = msg.get("chat") or {}
        chat_id = chat.get("id")
        if not chat_id:
            return
        text = (msg.get("text") or "").strip()
        low = text.lower()

        if low.startswith("/start") or low == "start":
            with _lock:
                _sessions.pop(chat_id, None)
                _last_reply.pop(chat_id, None)
            tg_send_text(chat_id, WELCOME)
            return
        if low.startswith("/help") or text == "मदद":
            tg_send_text(chat_id, HELP)
            return
        if low.startswith("/new") or low.startswith("/naya") or text == "नई बातचीत":
            with _lock:
                _sessions.pop(chat_id, None)
                _last_reply.pop(chat_id, None)
            tg_send_text(chat_id, "नई बातचीत शुरू हो गई। अब अपना सवाल पूछिए।")
            return
        if low.startswith("/form") or text in ("फ़ॉर्म सहायक", "फॉर्म सहायक"):
            parts = text.split(maxsplit=1)
            arg = parts[1].strip().lower() if len(parts) > 1 else ""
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
        elif msg.get("photo"):
            f = msg["photo"][-1]
            media = tg_download(f.get("file_id"))
            mime = "image/jpeg"
            if not text:
                text = "इस तस्वीर में जो लिखा है उसे पढ़कर बताइए और जवाब दीजिए।"
        elif msg.get("document"):
            doc = msg["document"]
            m = (doc.get("mime_type") or "").split(";")[0]
            if m == "application/pdf":
                media = tg_download(doc.get("file_id"))
                mime = m
                if not text:
                    text = "इस PDF की सामग्री पढ़कर जवाब दीजिए।"
            else:
                tg_send_text(chat_id, "अभी सिर्फ़ PDF फ़ाइल पढ़ सकता हूँ। फ़ोटो, आवाज़ या सवाल भेजिए।")
                return

        if not text:
            tg_send_text(chat_id, "कुछ लिखिए या आवाज़ भेजिए, मैं जवाब दूँगा।")
            return

        tg_call("sendChatAction", {"chat_id": chat_id, "action": "typing"})
        with _lock:
            history = list(_sessions.get(chat_id, []))
        raw = ask_gemini(text, history, media, mime, system=TG_SYSTEM)
        reply, fid, filename = make_reply(raw)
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
    return "ok", 200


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
        "version": "tg-1",
    })


_rem_load()
threading.Thread(target=_rem_loop, daemon=True).start()


if __name__ == "__main__":
    app.run(host="0.0.0.0", port=int(os.environ.get("PORT", 7860)))
