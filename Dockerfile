FROM python:3.11-slim
WORKDIR /app
RUN apt-get update && apt-get install -y --no-install-recommends ffmpeg fonts-indic && rm -rf /var/lib/apt/lists/*
COPY requirements.txt .
RUN pip install --no-cache-dir -r requirements.txt
RUN (playwright install --with-deps chromium || echo "chromium install failed")
COPY app.py maths.py kb.py syllabus.py deepdive.py kb_index.json.gz upsc_syllabus.json kb_extra_ignou.json.gz ./
ENV PORT=10000
CMD gunicorn -b 0.0.0.0:${PORT} --threads 8 --timeout 120 app:app
