# सुनो पढ़ो सहायक + Telegram bot

Flask app on Render (free plan).

- Web page: /<STUDY_LINK_KEY>/
- Telegram webhook: /tg/<TELEGRAM_WEBHOOK_SECRET>
- Health: /health (also pinged by .github/workflows/keepalive.yml every 5 minutes so the free instance does not sleep)

Environment variables: GEMINI_API_KEY, STUDY_LINK_KEY, TELEGRAM_TOKEN, TELEGRAM_WEBHOOK_SECRET.


## अपनी किताबों और नोट्स से जवाब (knowledge base)

- `kb_index.json.gz` - आज़ाद की अपनी किताबों और नोट्स का खोज-सूचकांक: 3053 हिस्से, लगभग 1 MB (gzip)।
- `kb.py` - सवाल से जुड़े अंश निकालता है। कोई embedding नहीं, सिर्फ़ शब्द-आधारित स्कोरिंग (BM25 जैसा), इसलिए free plan की छोटी memory में भी चलता है और शुरू होने में समय नहीं लेता।
- सवाल आने पर बॉट 6 अंश Gemini को देता है; जवाब उन्हीं अंशों से बनता है और अंत में "स्रोत:" पंक्ति में किताब और पेज (या इकाई) आता है। अगर अंशों में जवाब न हो तो बॉट साफ़ बताता है कि यह किताब से नहीं है।
- `/kitab सवाल` - सीधे खोज; `/kitab` अकेला - क्या-क्या मौजूद है उसकी सूची।
- आवाज़ वाले सवालों के लिए पहले सवाल का पाठ बनाया जाता है, फिर उसी से खोज होती है।

क्या-क्या शामिल है: 18 PDF - DSSSB MTS की 5 किताबें और SSC MTS की 4 किताबें, हर किताब दो खंडों में - और 32 यूनिवर्सिटी नोट्स: A050501T भारत में राष्ट्रवाद, A060501T तुलनात्मक सरकार एवं राजनीति, A060502T लोक प्रशासन के सिद्धांत, मध्यकालीन भारत - हर पेपर की इकाई 1 से 8।

नई किताब जोड़नी हो तो: सोर्स फ़ाइलें एक फ़ोल्डर में रखिए, `kb_manifest.json` में उसकी एक लाइन जोड़िए, फिर

    python3 build_kb.py /downloads

नया `kb_index.json.gz` बन जाएगा - उसे commit करके Render पर deploy कीजिए। (pdftotext चाहिए: poppler-utils।)

## IGNOU (eGyanKosh) की किताबें

- `kb_extra_ignou.json.gz` - eGyanKosh से IGNOU के कोर्स और यूनिट (राजनीति विज्ञान और लोक प्रशासन से शुरुआत)। `kb.py` इसे `kb_index.json.gz` के साथ जोड़कर पढ़ता है, इसलिए नई श्रेणी जोड़ने पर पुरानी फ़ाइल छेड़नी नहीं पड़ती।
- `fetch_ignou.py <handle>` - eGyanKosh का कोर्स पेज → ब्लॉक → यूनिट PDF उतारकर टेक्स्ट निकालता है (`/tmp/ignou/*.json`)।
- `build_kb.py` का `build_ignou('/tmp/ignou', 'kb_extra_ignou.json.gz')` उनसे नया shard बनाता है।
- ज़रूरी बात: eGyanKosh की हिंदी PDF में पुराना गैर-Unicode फ़ॉन्ट है, इसलिए उनका टेक्स्ट कचरा निकलता है। इसलिए अंग्रेज़ी वर्ज़न लिए जाते हैं; बॉट जवाब हिंदी में देता है।
