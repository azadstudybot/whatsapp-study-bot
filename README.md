# सुनो पढ़ो सहायक + Telegram bot

Flask app on Render (free plan).

- Web page: /<STUDY_LINK_KEY>/
- Telegram webhook: /tg/<TELEGRAM_WEBHOOK_SECRET>
- Health: /health (also pinged by .github/workflows/keepalive.yml every 5 minutes so the free instance does not sleep)

Environment variables: GEMINI_API_KEY, STUDY_LINK_KEY, TELEGRAM_TOKEN, TELEGRAM_WEBHOOK_SECRET.

