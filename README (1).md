# 🧠 StudyMind — an AI study notebook (NotebookLM-style)

Upload your study material, then chat with it, summarise it, turn it into notes, quizzes, a roadmap, a report, or an audio overview. Built with **Streamlit** and the **Groq API**.

## Features

| Tab | What it does |
|-----|--------------|
| 💬 Chat | Ask anything; answers cite your sources (or use "only from my sources" mode) |
| 📝 Summary & Review | TL;DR, detailed summary, lecture review, glossary, exam cram sheet, ELI12 |
| 🗺️ Roadmap | Week-by-week learning plan from your goal and/or sources |
| 🗒️ Notes | Outline, Cornell, flashcard Q&A, mind map, study guide |
| ❓ Quiz | Interactive multiple-choice quiz from your notes or sources, with score and explanations |
| 🎧 Audio | Spoken overview (script + MP3) |
| 📄 Report | Study / executive / research / technical report, download as Markdown or Word |

**Sources:** PDF, Word (.docx), PowerPoint (.pptx), .txt/.md, audio files (transcribed with Groq Whisper), web links, pasted text.

**Models:** the model list is loaded live from your Groq account, so you can switch between Llama, GPT-OSS, etc. from the sidebar. Speech-to-text uses Groq Whisper.

**Long documents:** small material is sent whole; large material is retrieved (chat) or condensed map-reduce style (other tabs) to fit Groq's rate limits.

## Run locally

```bash
python -m venv venv
source venv/bin/activate        # Windows: venv\Scripts\activate
pip install -r requirements.txt
streamlit run app.py
```

Get a free API key at <https://console.groq.com> and paste it in the sidebar. To avoid pasting it each time, create `.streamlit/secrets.toml` (never commit this file):

```toml
GROQ_API_KEY = "gsk_your_key_here"
```

## Deploy on Streamlit Community Cloud

1. Push `app.py`, `requirements.txt`, `README.md` to a GitHub repo.
2. Go to <https://share.streamlit.io> and sign in with GitHub.
3. Click **Create app** → **Deploy a public app from GitHub**.
4. Pick your repository, branch `main`, main file `app.py`.
5. Open **Advanced settings → Secrets** and add: `GROQ_API_KEY = "gsk_your_key_here"`.
6. Click **Deploy**.

> ⚠️ If the app is public, anyone can use your key's quota. Leave the secret out and let visitors paste their own key in the sidebar, or keep the app private.

## Tips

- Hitting rate limits (free tier)? Lower **Context budget** in the sidebar or use a smaller "instant" model.
- Scanned PDFs have no text layer and need OCR first.
- Audio overview uses Google TTS (gTTS), which needs internet access.
- Audio uploads must be under 25 MB.
