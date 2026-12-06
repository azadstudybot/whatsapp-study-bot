import os
import re
import tempfile
import threading
from collections import OrderedDict

import requests
from flask import Flask, request, jsonify
from google import genai
from google.genai import types
from docx import Document
from docx.oxml.ns import qn
from docx.shared import Pt

app = Flask(__name__)

WHATSAPP_TOKEN = os.environ["WHATSAPP_TOKEN"]
PHONE_NUMBER_ID = os.environ["PHONE_NUMBER_ID"]
VERIFY_TOKEN = os.environ["VERIFY_TOKEN"]
MODEL = os.environ.get("GEMINI_MODEL", "gemini-2.5-flash")
GRAPH = "https://graph.facebook.com/v21.0"
client = genai.Client(api_key=os.environ["GEMINI_API_KEY"])

SYSTEM_INSTRUCTION = """
आप एक सहायक WhatsApp AI बॉट हैं। हमेशा सरल हिंदी में उत्तर दें। उपयोगकर्ता पूर्ण दृष्टिबाधित है और स्क्रीन रीडर से पढ़ता है, इसलिए तालिका, इमोजी और भारी चिह्न न लगाएँ; छोटे वाक्य और सीधी संख्या वाली सूची रखें।
आपके मुख्य काम:
1. किताब और नोट्स बनाना
2. पुराने पेपर हल करना (कदम-दर-कदम)
3. विषय समझाना
4. सवालों के जवाब देना
5. संदेश और ईमेल का मसौदा लिखना
6. जब उपयोगकर्ता Word फ़ाइल माँगे, तो जवाब की पहली पंक्ति में सिर्फ़ [DOCX: शीर्षक] लिखें, और उसके नीचे पूरा पाठ दें।
"""

DOCX_MIME = "application/vnd.openxmlformats-officedocument.wordprocessingml.document"
HINDI_FONT = "Nirmala UI"

_seen = OrderedDict()
_lock = threading.Lock()


def _headers(json_body=True):
    h = {"Authorization": f"Bearer {WHATSAPP_TOKEN}"}
    if json_body:
        h["Content-Type"] = "application/json"
    return h


def send_text(to, text):
    text = text or "माफ़ कीजिए, जवाब नहीं बन पाया।"
    # WhatsApp text limit is 4096; split long replies.
    for i in range(0, len(text), 4000):
        requests.post(
            f"{GRAPH}/{PHONE_NUMBER_ID}/messages",
            headers=_headers(),
            json={"messaging_product": "whatsapp", "to": to, "type": "text",
                  "text": {"body": text[i:i + 4000]}},
            timeout=20,
        )


def send_document(to, media_id, filename):
    requests.post(
        f"{GRAPH}/{PHONE_NUMBER_ID}/messages",
        headers=_headers(),
        json={"messaging_product": "whatsapp", "to": to, "type": "document",
              "document": {"id": media_id, "filename": filename}},
        timeout=20,
    )


def upload_media(path, mime):
    with open(path, "rb") as f:
        r = requests.post(
            f"{GRAPH}/{PHONE_NUMBER_ID}/media",
            headers=_headers(False),
            files={"file": (os.path.basename(path), f, mime)},
            data={"messaging_product": "whatsapp"},
            timeout=60,
        )
    return r.json().get("id", "")


def download_media(media_id):
    meta = requests.get(f"{GRAPH}/{media_id}", headers=_headers(False), timeout=20).json()
    resp = requests.get(meta["url"], headers=_headers(False), timeout=60)
    return resp.content, meta.get("mime_type", "application/octet-stream")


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


def ask_gemini(prompt, media_bytes=None, mime_type=None):
    contents = []
    if media_bytes and mime_type:
        contents.append(types.Part.from_bytes(data=media_bytes, mime_type=mime_type))
    contents.append(prompt)
    response = client.models.generate_content(
        model=MODEL,
        contents=contents,
        config=types.GenerateContentConfig(system_instruction=SYSTEM_INSTRUCTION),
    )
    return response.text or ""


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

        reply = ask_gemini(text, media_bytes, mime)

        path = None
        filename = None
        m = re.search(r"\[DOCX:\s*(.*?)\]", reply)
        if m:
            title = m.group(1).strip() or "Document"
            body = (reply[:m.start()] + reply[m.end():]).strip()
            path = create_docx(title, body)
            filename = re.sub(r'[\\/:*?"<>|]', "_", title)[:60] + ".docx"
            reply = body
        send_text(sender, reply)
        if path:
            try:
                mid = upload_media(path, DOCX_MIME)
                if mid:
                    send_document(sender, mid, filename)
            finally:
                os.remove(path)
    except Exception as e:  # keep the bot alive; tell the user plainly
        print("error:", repr(e), flush=True)
        try:
            send_text(sender, "माफ़ कीजिए, कुछ गड़बड़ हो गई। थोड़ी देर बाद फिर भेजिए।")
        except Exception:
            pass


@app.route("/", methods=["GET"])
def home():
    return "ok", 200


@app.route("/webhook", methods=["GET", "POST"])
def webhook():
    if request.method == "GET":
        if request.args.get("hub.verify_token") == VERIFY_TOKEN:
            return request.args.get("hub.challenge", ""), 200
        return "Forbidden", 403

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
