import hmac
import json
import os
import re
import tempfile
import threading
import time
import uuid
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

MODEL = os.environ.get("GEMINI_MODEL", "gemini-2.5-flash")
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


def ask_gemini(prompt, history=None, media_bytes=None, mime_type=None):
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
    response = client.models.generate_content(
        model=MODEL,
        contents=contents,
        config=types.GenerateContentConfig(system_instruction=SYSTEM_INSTRUCTION),
    )
    return response.text or ""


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


if __name__ == "__main__":
    app.run(host="0.0.0.0", port=int(os.environ.get("PORT", 7860)))
