import base64
import hmac
import io
import json
import os
import re
import subprocess
import tempfile
import threading
import time
import wave
from collections import OrderedDict

import requests
from flask import Flask, request, jsonify, abort

app = Flask(__name__)

# ---------- config ----------
def _secret_file(name):
    for p in ("/etc/secrets/" + name, os.path.join(os.path.dirname(os.path.abspath(__file__)), name)):
        try:
            with open(p) as f:
                v = f.read().strip()
            if v:
                return v
        except OSError:
            pass
    return ""


TOKEN = (os.environ.get("GROK_TELEGRAM_TOKEN") or _secret_file("grok_telegram_token")).strip()
SECRET = (os.environ.get("GROK_WEBHOOK_SECRET") or _secret_file("grok_webhook_secret")).strip()
GEMINI_KEY = os.environ.get("GEMINI_API_KEY", "")
API = ("https://api.telegram.org/bot" + TOKEN) if TOKEN else ""
MODEL = os.environ.get("GEMINI_MODEL", "gemini-3.5-flash")
MODELS = [MODEL, "gemini-3.5-flash-lite", "gemini-2.5-flash"]
TTS_MODEL = os.environ.get("GEMINI_TTS_MODEL", "gemini-2.5-flash-preview-tts")
TTS_VOICE = os.environ.get("GEMINI_TTS_VOICE", "Kore")

SYSTEM = """
आप आज़ाद के निजी सहायक हैं - एक आम AI सहायक, सिर्फ़ पढ़ाई का नहीं।
उपयोगकर्ता पूरी तरह दृष्टिबाधित हैं और स्क्रीन रीडर से सुनते हैं।
नियम:
1. सरल हिंदी, छोटे वाक्य। ज़्यादा से ज़्यादा पाँच छोटे वाक्य, क्योंकि हर जवाब आवाज़ में भी सुनाया जाता है।
2. किसी भी विषय पर जवाब दें - पढ़ाई, काम, सेहत, सफ़र, खाना, तकनीक, भाषा, हिसाब, सलाह।
3. दिखने वाली बात कभी न लिखें - "देखिए", "यहाँ देखें", "ऊपर दिया है", "चित्र में" जैसे शब्द नहीं।
4. तारे, हैश, इमोजी और तालिका न लगाएँ।
5. पक्का न पता हो तो साफ़ कहें कि पता नहीं - बना-बनाया जवाब न दें।
6. गणित का सवाल हो तो जवाब जाँचकर दें।
"""

HELP = """मैं आपका सहायक हूँ। कुछ भी पूछिए - लिखकर या बोलकर।

जो कर सकता हूँ:
1. किसी भी विषय का सवाल - जवाब लिखकर और आवाज़ में
2. आवाज़ में सवाल भेजिए, सुनकर जवाब दूँगा
3. फ़ोटो या PDF भेजकर उसके बारे में पूछिए
4. /open लिंक - कोई सार्वजनिक पेज पढ़कर हिंदी में बताऊँगा
5. /new - नई बातचीत, /voice - पिछला जवाब आवाज़ में

जो नहीं कर सकता, साफ़ बात:
- तस्वीरें या चित्र बनाना - इस की में मुफ़्त में नहीं मिलता
- इंटरनेट पर खुद खोज करना - मुफ़्त में सर्च नहीं मिलता; लिंक देंगे तो वह पेज पढ़ लूँगा
- लाइव फ़ोन कॉल जैसी बातचीत - यहाँ संदेश से बात होती है
"""

_sessions = {}
_last = {}
_seen = OrderedDict()
_lock = threading.Lock()


def tg(method, params=None, files=None, timeout=90):
    if not API:
        return None
    try:
        if files:
            r = requests.post(API + "/" + method, data=params or {}, files=files, timeout=timeout)
        else:
            r = requests.post(API + "/" + method, json=params or {}, timeout=timeout)
        j = r.json()
        if not j.get("ok"):
            print("tg error", method, str(j)[:250], flush=True)
        return j
    except Exception as e:
        print("tg exception", method, repr(e)[:200], flush=True)
        return None


def send_text(chat_id, text):
    text = (text or "").strip() or "माफ़ कीजिए, जवाब नहीं बन पाया।"
    for i in range(0, len(text), 3500):
        tg("sendMessage", {"chat_id": chat_id, "text": text[i:i + 3500], "disable_web_page_preview": True})


def gen(prompt, system=None, media=None, mime=None):
    url = "https://generativelanguage.googleapis.com/v1beta/models/%s:generateContent?key=%s"
    parts = []
    if media and mime:
        parts.append({"inline_data": {"mime_type": mime, "data": base64.b64encode(media).decode()}})
    parts.append({"text": prompt})
    body = {"contents": [{"role": "user", "parts": parts}],
            "systemInstruction": {"parts": [{"text": system or SYSTEM}]}}
    last = None
    for m in MODELS:
        try:
            r = requests.post(url % (m, GEMINI_KEY), json=body, timeout=120)
            if r.status_code == 200:
                cand = (r.json().get("candidates") or [{}])[0]
                txt = "".join(p.get("text", "") for p in (cand.get("content", {}).get("parts") or []))
                if txt.strip():
                    return txt.strip()
            last = "%s %s" % (r.status_code, r.text[:200])
            print("gen fallback", m, last, flush=True)
        except Exception as e:
            last = repr(e)[:200]
            print("gen error", m, last, flush=True)
    raise RuntimeError(last or "no answer")


def tts_wav(text):
    url = ("https://generativelanguage.googleapis.com/v1beta/models/" + TTS_MODEL +
           ":generateContent?key=" + GEMINI_KEY)
    body = {"contents": [{"parts": [{"text": text[:1200]}]}],
            "generationConfig": {"responseModalities": ["AUDIO"],
                                 "speechConfig": {"voiceConfig": {"prebuiltVoiceConfig": {"voiceName": TTS_VOICE}}}}}
    try:
        r = requests.post(url, json=body, timeout=120)
        if r.status_code != 200:
            print("tts http", r.status_code, r.text[:200], flush=True)
            return None
        part = r.json()["candidates"][0]["content"]["parts"][0]
        data = base64.b64decode(part["inlineData"]["data"])
        rate = 24000
        m = re.search(r"rate=(\d+)", part["inlineData"].get("mimeType", ""))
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
        print("tts error", repr(e)[:200], flush=True)
        return None


def to_ogg(src):
    try:
        import shutil
        ff = shutil.which("ffmpeg")
        if not ff:
            import imageio_ffmpeg
            ff = imageio_ffmpeg.get_ffmpeg_exe()
        fd, out = tempfile.mkstemp(suffix=".ogg")
        os.close(fd)
        p = subprocess.run([ff, "-y", "-i", src, "-c:a", "libopus", "-b:a", "32k",
                            "-ar", "48000", "-ac", "1", out], capture_output=True, text=True, timeout=180)
        return out if p.returncode == 0 else None
    except Exception as e:
        print("ffmpeg error", repr(e)[:200], flush=True)
        return None


def send_voice(chat_id, text):
    clean = re.sub(r"[*#`_|<>{}~^\\]", " ", text or "")
    clean = re.sub(r"\s+", " ", clean).strip()
    if not clean:
        return
    wav = tts_wav(clean)
    if not wav:
        return
    ogg = to_ogg(wav)
    if not ogg:
        return
    try:
        with open(ogg, "rb") as f:
            tg("sendVoice", {"chat_id": chat_id}, files={"voice": ("jawab.ogg", f, "audio/ogg")}, timeout=180)
    except Exception as e:
        print("send voice error", repr(e)[:200], flush=True)


def download(file_id):
    j = tg("getFile", {"file_id": file_id})
    if not j or not j.get("ok"):
        return None
    path = j["result"].get("file_path")
    if not path:
        return None
    try:
        r = requests.get("https://api.telegram.org/file/bot" + TOKEN + "/" + path, timeout=120)
        return r.content if r.ok else None
    except Exception:
        return None


def answer(chat_id, text, media=None, mime=None):
    tg("sendChatAction", {"chat_id": chat_id, "action": "typing"})
    with _lock:
        hist = list(_sessions.get(chat_id, []))
    prompt = text
    if hist:
        prev = "\n".join("%s: %s" % (h["role"], h["text"]) for h in hist[-6:])
        prompt = "पिछली बात:\n" + prev + "\n\nअब यह सवाल: " + text
    try:
        ans = gen(prompt, media=media, mime=mime)
    except Exception as e:
        print("answer error", repr(e)[:200], flush=True)
        send_text(chat_id, "माफ़ कीजिए, अभी जवाब नहीं बन पाया। थोड़ी देर बाद फिर भेजिए।")
        return
    send_text(chat_id, ans)
    send_voice(chat_id, ans)
    with _lock:
        h = _sessions.setdefault(chat_id, [])
        h.append({"role": "user", "text": text[:800]})
        h.append({"role": "assistant", "text": ans[:2000]})
        del h[:-8]
        _last[chat_id] = ans


def handle(update):
    try:
        msg = update.get("message") or update.get("edited_message")
        if not msg:
            return
        chat_id = (msg.get("chat") or {}).get("id")
        if not chat_id:
            return
        text = (msg.get("text") or "").strip()
        low = text.lower()
        if low.startswith("/start"):
            with _lock:
                _sessions.pop(chat_id, None)
            send_text(chat_id, "नमस्ते! मैं आपका सहायक हूँ। कुछ भी पूछिए - लिखकर या बोलकर। /help से पूरी सूची।")
            send_voice(chat_id, "नमस्ते। मैं आपका सहायक हूँ। कुछ भी पूछिए, लिखकर या बोलकर।")
            return
        if low.startswith("/help"):
            send_text(chat_id, HELP)
            return
        if low.startswith("/new"):
            with _lock:
                _sessions.pop(chat_id, None)
            send_text(chat_id, "नई बातचीत शुरू हो गई।")
            return
        if low.startswith("/voice"):
            last = _last.get(chat_id)
            if not last:
                send_text(chat_id, "पहले कोई सवाल पूछिए।")
                return
            send_voice(chat_id, last)
            return
        if low.startswith("/open"):
            rest = text[5:].strip()
            if not rest:
                send_text(chat_id, "कौन सा पेज? ऐसे भेजिए: /open https://example.com")
                return
            bits = rest.split(maxsplit=1)
            url = bits[0]
            q = bits[1] if len(bits) > 1 else "इस पेज में क्या लिखा है, छोटे में बताइए।"
            if not re.match(r"^https?://", url, re.I):
                url = "https://" + url
            tg("sendChatAction", {"chat_id": chat_id, "action": "typing"})
            try:
                from playwright.sync_api import sync_playwright
                with sync_playwright() as p:
                    b = p.chromium.launch(headless=True, args=["--no-sandbox", "--disable-dev-shm-usage",
                                                               "--disable-gpu", "--no-zygote", "--single-process"])
                    try:
                        pg = b.new_page()
                        pg.goto(url, timeout=45000, wait_until="domcontentloaded")
                        if pg.query_selector("input[type=password]"):
                            send_text(chat_id, "इस पेज पर लॉगिन माँगा जा रहा है। मैं लॉगिन नहीं करता, यहीं रोक रहा हूँ।")
                            return
                        body = (pg.inner_text("body") or "")[:12000]
                        title = pg.title()
                    finally:
                        try:
                            b.close()
                        except Exception:
                            pass
                ans = gen("पेज: %s\nसवाल: %s\n\nपाठ:\n%s" % (title, q, body))
                send_text(chat_id, ans + "\n\nलिंक: " + url)
                send_voice(chat_id, ans)
            except Exception as e:
                print("open error", repr(e)[:250], flush=True)
                send_text(chat_id, "पेज नहीं खुल पाया। लिंक जाँचिए।")
            return

        media = None
        mime = None
        if msg.get("voice") or msg.get("audio"):
            f = msg.get("voice") or msg.get("audio")
            media = download(f.get("file_id"))
            mime = (f.get("mime_type") or "audio/ogg").split(";")[0]
            if not text:
                text = "यह आवाज़ सुनकर जवाब दीजिए।"
        elif msg.get("photo"):
            f = msg["photo"][-1]
            media = download(f.get("file_id"))
            mime = "image/jpeg"
            if not text:
                text = msg.get("caption") or "इस तस्वीर में जो है उसे बताइए और जवाब दीजिए।"
        elif msg.get("document"):
            doc = msg["document"]
            m = (doc.get("mime_type") or "").split(";")[0]
            if m == "application/pdf" or m.startswith("image/"):
                media = download(doc.get("file_id"))
                mime = m
                if not text:
                    text = msg.get("caption") or "इस फ़ाइल के आधार पर जवाब दीजिए।"
            else:
                send_text(chat_id, "अभी PDF, फ़ोटो और आवाज़ पढ़ सकता हूँ।")
                return
        if not text:
            send_text(chat_id, "कुछ लिखिए या बोलिए।")
            return
        answer(chat_id, text, media, mime)
    except Exception as e:
        print("handle error", repr(e)[:300], flush=True)


@app.route("/health")
def health():
    return "ok", 200


@app.route("/tg/<secret>", methods=["POST"])
def webhook(secret):
    if not TOKEN:
        return jsonify({"status": "no token"}), 200
    if not SECRET or not hmac.compare_digest(secret, SECRET):
        abort(404)
    hdr = request.headers.get("X-Telegram-Bot-Api-Secret-Token", "")
    if hdr and not hmac.compare_digest(hdr, SECRET):
        abort(403)
    upd = request.get_json(silent=True) or {}
    uid = upd.get("update_id")
    with _lock:
        if uid is not None:
            if uid in _seen:
                return jsonify({"ok": True})
            _seen[uid] = 1
            while len(_seen) > 500:
                _seen.popitem(last=False)
    threading.Thread(target=handle, args=(upd,), daemon=True).start()
    return jsonify({"ok": True})


@app.route("/tg/<secret>/status")
def status(secret):
    if not SECRET or not hmac.compare_digest(secret, SECRET):
        abort(404)
    info = tg("getMe", {}) or {}
    return jsonify({"bot": (info.get("result") or {}).get("username"),
                    "token_set": bool(TOKEN), "gemini_key_set": bool(GEMINI_KEY),
                    "model": MODEL, "chats": len(_sessions), "version": "grok-1"})


if __name__ == "__main__":
    app.run(host="0.0.0.0", port=int(os.environ.get("PORT", 7860)))
