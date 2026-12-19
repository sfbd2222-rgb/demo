# Voter PDF to Excel Converter
1. `backend/` ফোল্ডারটি Render বা Railway-তে deploy করুন (Start command: `uvicorn app:app --host 0.0.0.0 --port $PORT`)।
2. Environment Variable-এ `ACCESS_KEYS` সেট করুন।
3. `frontend/index.html` GitHub Pages-এ চালু করে Backend URL ও Access Key দিয়ে PDF convert করুন।
