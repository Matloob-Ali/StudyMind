"""StudyMind - a NotebookLM-style study assistant built with Streamlit + Groq.

Add sources (PDF, Word, PowerPoint, text, audio, web pages, pasted text) and then:
chat with them, summarise, build roadmaps, make notes, quizzes, reports and audio overviews.
"""
import hashlib
import io
import ipaddress
import json
import math
import os
import re
import socket
import time
from collections import Counter
from contextlib import contextmanager
from urllib.parse import urlparse

import groq
import requests
import streamlit as st
from bs4 import BeautifulSoup
from docx import Document
from groq import Groq
from gtts import gTTS
from pptx import Presentation
from pypdf import PdfReader

# ----------------------------------------------------------------------------
# Constants
# ----------------------------------------------------------------------------
APP_TITLE = "StudyMind"
# Used only if the live model list can't be fetched from Groq.
FALLBACK_MODELS = [
    "llama-3.3-70b-versatile",
    "llama-3.1-8b-instant",
    "openai/gpt-oss-120b",
    "openai/gpt-oss-20b",
]
PREFERRED_MODELS = ["llama-3.3-70b-versatile", "openai/gpt-oss-120b", "llama-3.1-8b-instant"]
WHISPER_MODELS = ["whisper-large-v3-turbo", "whisper-large-v3"]
LANGS = {  # display name -> gTTS / language code
    "English": "en", "Urdu": "ur", "Hindi": "hi", "Arabic": "ar",
    "French": "fr", "Spanish": "es", "German": "de",
}
DOC_EXT = ["pdf", "docx", "pptx", "txt", "md"]
AUDIO_EXT = ["mp3", "wav", "m4a", "ogg", "flac", "webm", "mp4", "mpeg", "mpga"]
MAX_AUDIO_BYTES = 25 * 1024 * 1024  # Groq free-tier file limit
MAX_SOURCE_CHARS = 1_000_000
DOCX_MIME = "application/vnd.openxmlformats-officedocument.wordprocessingml.document"


class AppError(Exception):
    """An error with a message that is safe to show to the user."""


# ----------------------------------------------------------------------------
# Text extraction
# ----------------------------------------------------------------------------
def read_pdf(data: bytes) -> str:
    reader = PdfReader(io.BytesIO(data))
    if reader.is_encrypted:
        try:
            reader.decrypt("")
        except Exception:
            raise AppError("This PDF is password-protected.")
    pages = []
    for i, page in enumerate(reader.pages, 1):
        text = (page.extract_text() or "").strip()
        if text:
            pages.append(f"[Page {i}]\n{text}")
    return "\n\n".join(pages)


def read_docx(data: bytes) -> str:
    doc = Document(io.BytesIO(data))
    parts = [p.text for p in doc.paragraphs if p.text.strip()]
    for table in doc.tables:
        for row in table.rows:
            cells = [c.text.strip() for c in row.cells if c.text.strip()]
            if cells:
                parts.append(" | ".join(cells))
    return "\n".join(parts)


def read_pptx(data: bytes) -> str:
    prs = Presentation(io.BytesIO(data))
    out = []
    for i, slide in enumerate(prs.slides, 1):
        lines = []
        for shape in slide.shapes:
            if getattr(shape, "has_text_frame", False) and shape.text_frame.text.strip():
                lines.append(shape.text_frame.text.strip())
        if slide.has_notes_slide and slide.notes_slide.notes_text_frame is not None:
            note = slide.notes_slide.notes_text_frame.text.strip()
            if note:
                lines.append(f"(Speaker notes: {note})")
        if lines:
            out.append(f"[Slide {i}]\n" + "\n".join(lines))
    return "\n\n".join(out)


def transcribe_audio(client, filename: str, data: bytes, model: str) -> str:
    if len(data) > MAX_AUDIO_BYTES:
        raise AppError(f"'{filename}' is larger than 25 MB. Please upload a shorter/compressed audio file.")
    try:
        res = client.audio.transcriptions.create(file=(filename, data), model=model)
    except groq.RateLimitError:
        raise AppError("Groq rate limit reached while transcribing. Wait a minute and try again.")
    except groq.APIStatusError as e:
        raise AppError(f"Transcription failed ({e.status_code}): {getattr(e, 'message', e)}")
    except groq.APIConnectionError:
        raise AppError("Could not connect to Groq. Check your internet connection.")
    return (getattr(res, "text", None) or str(res)).strip()


def is_safe_url(url: str) -> bool:
    """Block localhost/private-network targets (basic SSRF protection)."""
    host = urlparse(url).hostname
    if not host:
        return False
    try:
        for info in socket.getaddrinfo(host, None):
            ip = ipaddress.ip_address(info[4][0])
            if ip.is_private or ip.is_loopback or ip.is_link_local or ip.is_reserved:
                return False
    except Exception:
        return False
    return True


def fetch_url(url: str):
    """Return (title, text) for a web page or PDF link."""
    url = url.strip()
    if not re.match(r"^https?://", url, re.I):
        url = "https://" + url
    if not is_safe_url(url):
        raise AppError("That URL can't be fetched (invalid or private address).")
    try:
        r = requests.get(url, timeout=20, headers={"User-Agent": "Mozilla/5.0 (StudyMind)"})
        r.raise_for_status()
    except requests.RequestException as e:
        raise AppError(f"Could not fetch the page: {e}")
    if "pdf" in r.headers.get("content-type", "").lower() or url.lower().endswith(".pdf"):
        return urlparse(url).netloc + " (PDF)", read_pdf(r.content)
    soup = BeautifulSoup(r.text, "html.parser")
    for tag in soup(["script", "style", "nav", "footer", "header", "aside", "noscript", "form"]):
        tag.decompose()
    title = (soup.title.string.strip() if soup.title and soup.title.string else urlparse(url).netloc)
    text = re.sub(r"\n\s*\n+", "\n\n", soup.get_text("\n")).strip()
    return title[:80], text


def extract_upload(client, name: str, data: bytes, whisper_model: str) -> str:
    ext = name.rsplit(".", 1)[-1].lower() if "." in name else ""
    if ext == "pdf":
        return read_pdf(data)
    if ext == "docx":
        return read_docx(data)
    if ext == "pptx":
        return read_pptx(data)
    if ext in ("txt", "md"):
        return data.decode("utf-8", errors="replace")
    if ext in AUDIO_EXT:
        return transcribe_audio(client, name, data, whisper_model)
    raise AppError(f"Unsupported file type: .{ext}")


# ----------------------------------------------------------------------------
# Chunking + lightweight retrieval (BM25) - no heavy ML dependencies
# ----------------------------------------------------------------------------
def tokenize(text: str):
    return re.findall(r"\w+", text.lower())


def chunk_text(name: str, text: str, size: int = 1200, overlap: int = 200):
    text = text.strip()
    chunks, start = [], 0
    while start < len(text):
        end = min(len(text), start + size)
        if end < len(text):
            space = text.rfind(" ", start + size // 2, end)
            if space != -1:
                end = space
        chunks.append((name, text[start:end]))
        if end >= len(text):
            break
        start = max(end - overlap, start + 1)
    return chunks


def bm25_rank(query: str, chunks, k: int = 6):
    if not chunks:
        return []
    docs = [tokenize(c[1]) for c in chunks]
    n = len(docs)
    avgdl = (sum(len(d) for d in docs) / n) or 1
    df = Counter()
    for d in docs:
        df.update(set(d))
    q_terms = set(tokenize(query))
    scored = []
    for i, d in enumerate(docs):
        tf = Counter(d)
        score = 0.0
        for t in q_terms:
            if t in tf:
                idf = math.log(1 + (n - df[t] + 0.5) / (df[t] + 0.5))
                score += idf * tf[t] * 2.2 / (tf[t] + 1.2 * (0.25 + 0.75 * len(d) / avgdl))
        scored.append((score, i))
    scored.sort(reverse=True)
    top = [i for s, i in scored[:k] if s > 0]
    if not top:  # generic question: spread picks across the material
        step = max(1, n // k)
        top = list(range(0, n, step))[:k]
    return [chunks[i] for i in top]


# ----------------------------------------------------------------------------
# Groq helpers
# ----------------------------------------------------------------------------
def resolve_key() -> str:
    key = st.session_state.get("api_key_input", "").strip()
    if key:
        return key
    try:
        key = str(st.secrets.get("GROQ_API_KEY", "")).strip()
        if key:
            return key
    except Exception:
        pass
    return os.environ.get("GROQ_API_KEY", "").strip()


def get_client():
    key = resolve_key()
    if not key:
        raise AppError("Add your Groq API key in the sidebar (or set GROQ_API_KEY in Streamlit secrets).")
    return Groq(api_key=key)


@st.cache_data(ttl=3600, show_spinner=False)
def fetch_models(api_key: str):
    """Live list of chat-capable models for this key (failures are not cached)."""
    ids = [m.id for m in Groq(api_key=api_key).models.list().data]
    skip = ("whisper", "tts", "guard", "orpheus", "playai", "embed", "safeguard")
    return sorted(i for i in ids if not any(s in i.lower() for s in skip))


def pick_default(models):
    for preferred in PREFERRED_MODELS:
        if preferred in models:
            return models.index(preferred)
    return 0


def strip_think(text: str) -> str:
    return re.sub(r"<think>.*?</think>", "", text, flags=re.S).strip()


def llm(system, user, *, model, temperature=0.4, max_tokens=2048, json_mode=False, history=None):
    client = get_client()
    messages = [{"role": "system", "content": system}]
    if history:
        messages += history
    messages.append({"role": "user", "content": user})
    kwargs = dict(model=model, messages=messages, temperature=temperature, max_tokens=max_tokens)
    if json_mode:
        kwargs["response_format"] = {"type": "json_object"}
    for attempt in range(4):
        try:
            res = client.chat.completions.create(**kwargs)
            return strip_think(res.choices[0].message.content or "")
        except groq.RateLimitError:
            if attempt == 3:
                raise AppError("Groq rate limit reached. Wait a minute, lower the context budget, or pick a different model.")
            time.sleep(5 * (attempt + 1))
        except groq.AuthenticationError:
            raise AppError("Groq rejected the API key. Please check it.")
        except groq.BadRequestError as e:
            if "response_format" in kwargs:  # model may not support JSON mode - retry without
                kwargs.pop("response_format")
                continue
            raise AppError(f"Groq rejected the request: {getattr(e, 'message', e)}")
        except groq.APIConnectionError:
            raise AppError("Could not connect to Groq. Check your internet connection.")
        except groq.APIStatusError as e:
            hint = " The input is too large for this model - lower the context budget." if e.status_code == 413 else ""
            raise AppError(f"Groq error {e.status_code}.{hint} {getattr(e, 'message', '')}".strip())
    raise AppError("The request failed after several attempts.")


def condense(text, budget, model, cache):
    """Map-reduce: compress very long material until it fits the context budget."""
    key = hashlib.md5(f"{budget}|{model}|{text}".encode()).hexdigest()
    if key in cache:
        return cache[key]
    current, rounds = text, 0
    with st.status("Long material detected - condensing it to fit the model...", expanded=False) as status:
        while len(current) > budget and rounds < 3:
            pieces = [c[1] for c in chunk_text("", current, size=max(3000, budget // 2), overlap=0)]
            if len(pieces) > 40:
                raise AppError("Your sources are too large. Untick some sources or upload smaller files.")
            summaries = []
            for i, piece in enumerate(pieces, 1):
                status.update(label=f"Condensing part {i}/{len(pieces)} (round {rounds + 1})...")
                summaries.append(llm(
                    "You compress study material. Keep every important fact, definition, number, name and example. "
                    "Remove filler. Output dense bullet-point notes only.",
                    f"Compress this to roughly 25% of its length:\n\n{piece}",
                    model=model, temperature=0.1, max_tokens=1200))
            current = "\n\n".join(summaries)
            rounds += 1
        status.update(label="Condensed.", state="complete")
    current = current[:budget]
    cache[key] = current
    return current


def parse_json(text: str):
    text = text.strip()
    try:
        return json.loads(text)
    except json.JSONDecodeError:
        m = re.search(r"\{.*\}", text, re.S)
        if not m:
            raise AppError("The model did not return valid JSON. Try again or choose another model.")
        try:
            return json.loads(m.group(0))
        except json.JSONDecodeError:
            raise AppError("The model returned malformed JSON. Try again or choose another model.")


def normalise_quiz(data):
    questions = data.get("questions", []) if isinstance(data, dict) else []
    cleaned = []
    for q in questions:
        try:
            opts = [str(o).strip() for o in q["options"]]
            idx = q.get("answer_index")
            if not isinstance(idx, int):
                ans = str(q.get("answer", "")).strip()
                if len(ans) == 1 and ans.upper() in "ABCDEF":
                    idx = "ABCDEF".index(ans.upper())
                elif ans in opts:
                    idx = opts.index(ans)
            if len(opts) >= 2 and isinstance(idx, int) and 0 <= idx < len(opts):
                cleaned.append({
                    "question": str(q["question"]).strip(),
                    "options": opts,
                    "answer_index": idx,
                    "explanation": str(q.get("explanation", "")).strip(),
                })
        except (KeyError, TypeError):
            continue
    if not cleaned:
        raise AppError("Could not build a valid quiz from the model's answer. Please try again.")
    return cleaned


# ----------------------------------------------------------------------------
# Export helpers
# ----------------------------------------------------------------------------
def _add_runs(paragraph, text):
    for i, part in enumerate(re.split(r"\*\*(.+?)\*\*", text)):
        if part:
            run = paragraph.add_run(part.replace("`", "").replace("*", ""))
            run.bold = i % 2 == 1


def md_to_docx(md: str) -> bytes:
    doc = Document()
    for raw in md.splitlines():
        line = raw.rstrip()
        stripped = line.strip()
        if not stripped:
            continue
        m = re.match(r"^(#{1,4})\s+(.*)", stripped)
        if m:
            doc.add_heading(m.group(2).replace("*", "").replace("`", ""), level=len(m.group(1)))
        elif stripped.startswith("|"):
            if re.match(r"^\|?[\s:\-|]+\|?$", stripped):
                continue
            _add_runs(doc.add_paragraph(), " | ".join(c.strip() for c in stripped.strip("|").split("|")))
        elif re.match(r"^[-*\u2022]\s+", stripped):
            _add_runs(doc.add_paragraph(style="List Bullet"), re.sub(r"^[-*\u2022]\s+", "", stripped))
        elif re.match(r"^\d+[.)]\s+", stripped):
            _add_runs(doc.add_paragraph(style="List Number"), re.sub(r"^\d+[.)]\s+", "", stripped))
        else:
            _add_runs(doc.add_paragraph(), stripped)
    buf = io.BytesIO()
    doc.save(buf)
    return buf.getvalue()


def clean_for_tts(text: str) -> str:
    text = re.sub(r"[#*_`>|]", "", text)
    text = re.sub(r"\[.*?\]\(.*?\)", "", text)
    return re.sub(r"\s+\n", "\n", text).strip()


def make_audio(text: str, lang: str) -> bytes:
    try:
        buf = io.BytesIO()
        gTTS(text=clean_for_tts(text), lang=lang).write_to_fp(buf)
        return buf.getvalue()
    except Exception as e:
        raise AppError(f"Audio generation failed (needs internet access to Google TTS): {e}")


def quiz_to_md(quiz) -> str:
    lines = ["# Quiz", ""]
    for i, q in enumerate(quiz, 1):
        lines.append(f"**{i}. {q['question']}**")
        for j, o in enumerate(q["options"]):
            lines.append(f"- {'ABCDEF'[j]}. {o}")
        lines.append(f"\n*Answer: {'ABCDEF'[q['answer_index']]}. {q['options'][q['answer_index']]}* - {q['explanation']}\n")
    return "\n".join(lines)


# ====== UI ======
st.set_page_config(page_title=f"{APP_TITLE} - AI study notebook", page_icon="\U0001F9E0", layout="wide")

for _k, _v in {"sources": {}, "chat": [], "outputs": {}, "quiz": [], "quiz_done": False,
               "condensed": {}, "audio": None}.items():
    if _k not in st.session_state:
        st.session_state[_k] = _v


@contextmanager
def guard():
    try:
        yield
    except AppError as e:
        st.error(str(e))


# ---- Sidebar: settings ------------------------------------------------------
with st.sidebar:
    st.title(f"\U0001F9E0 {APP_TITLE}")
    st.caption("Your AI study notebook, powered by Groq")
    st.text_input("Groq API key", type="password", key="api_key_input",
                  help="Get a free key at console.groq.com. It is only kept in this browser session.")
    api_key = resolve_key()
    models = []
    if api_key:
        try:
            models = fetch_models(api_key)
        except Exception:
            st.warning("Couldn't load the model list - check your API key. Using defaults.")
    if not models:
        models = FALLBACK_MODELS
    model = st.selectbox("AI model", models, index=pick_default(models),
                         help="Big models write better; small 'instant' models are faster and have higher rate limits.")
    whisper_model = st.selectbox("Speech-to-text model", WHISPER_MODELS)
    lang_name = st.selectbox("Output language", list(LANGS))
    lang_code = LANGS[lang_name]
    budget = st.slider("Context budget (characters)", 4000, 60000, 12000, 1000,
                       help="How much source text is sent to the model at once. Lower it if you hit rate limits "
                            "(free tier); longer material is automatically condensed.")
    strict = st.toggle("Answer only from my sources", value=False,
                       help="Off: sources first, then general knowledge (clearly labelled).")
    if st.button("\U0001F5D1 Reset everything", use_container_width=True):
        for k in list(st.session_state.keys()):
            if k != "api_key_input":
                del st.session_state[k]
        st.rerun()


def system(extra: str = "") -> str:
    return (f"You are {APP_TITLE}, an expert study assistant like Google NotebookLM. "
            f"Write in {lang_name}. Use clean Markdown. {extra}").strip()


def active_sources():
    return {n: t for n, t in st.session_state.sources.items() if st.session_state.get(f"use_{n}", True)}


def sources_text(active):
    return "\n\n".join(f"### SOURCE: {n}\n{t}" for n, t in active.items())


def get_context(optional=False) -> str:
    active = active_sources()
    if not active:
        if optional:
            return ""
        raise AppError("Add at least one source first (and keep it ticked).")
    full = sources_text(active)
    if len(full) <= budget:
        return full
    return condense(full, budget, model, st.session_state.condensed)


def chat_context(question: str) -> str:
    active = active_sources()
    if not active:
        return ""
    full = sources_text(active)
    if len(full) <= budget:
        return full
    chunks = []
    for n, t in active.items():
        chunks += chunk_text(n, t)
    k = max(3, budget // 1200)
    picked = bm25_rank(question, chunks, k=k)
    return "\n\n".join(f"### SOURCE: {n}\n{t}" for n, t in picked)[:budget]


def remove_source(name):
    st.session_state.sources.pop(name, None)
    st.session_state.pop(f"use_{name}", None)


def show_output(key: str, filename: str):
    out = st.session_state.outputs.get(key)
    if not out:
        return
    st.divider()
    st.markdown(out)
    c1, c2, _ = st.columns([1, 1, 3])
    c1.download_button("\u2B07\uFE0F Markdown", out, file_name=f"{filename}.md", mime="text/markdown", key=f"dl_md_{key}")
    c2.download_button("\u2B07\uFE0F Word (.docx)", md_to_docx(out), file_name=f"{filename}.docx",
                       mime=DOCX_MIME, key=f"dl_docx_{key}")


# ---- Sources ----------------------------------------------------------------
st.header("\U0001F4DA Sources")
with st.expander("Add sources", expanded=not st.session_state.sources):
    files = st.file_uploader("Upload documents or audio", type=DOC_EXT + AUDIO_EXT,
                             accept_multiple_files=True, key="uploader",
                             help="PDF, Word, PowerPoint, text/Markdown, or audio (transcribed with Whisper).")
    url = st.text_input("...or a web page / PDF link", key="url_input", placeholder="https://en.wikipedia.org/wiki/...")
    pasted_title = st.text_input("...or paste text - title", key="paste_title", placeholder="My lecture notes")
    pasted = st.text_area("Pasted text", key="paste_text", height=120)

    if st.button("\u2795 Add to notebook", type="primary"):
        added = 0
        with guard():
            client = None
            for f in files or []:
                if f.name in st.session_state.sources:
                    st.info(f"'{f.name}' is already added.")
                    continue
                try:
                    if client is None and f.name.rsplit(".", 1)[-1].lower() in AUDIO_EXT:
                        client = get_client()
                    with st.spinner(f"Reading {f.name}..."):
                        text = extract_upload(client, f.name, f.getvalue(), whisper_model)
                except AppError as e:
                    st.error(f"{f.name}: {e}")
                    continue
                except Exception as e:
                    st.error(f"{f.name}: could not read this file ({type(e).__name__}).")
                    continue
                if not text.strip():
                    st.warning(f"No text found in '{f.name}' (scanned PDFs need OCR).")
                    continue
                st.session_state.sources[f.name] = text[:MAX_SOURCE_CHARS]
                added += 1
            if url.strip():
                try:
                    with st.spinner("Fetching page..."):
                        title, text = fetch_url(url)
                    if text.strip():
                        name = title if title not in st.session_state.sources else f"{title} ({len(st.session_state.sources)})"
                        st.session_state.sources[name] = text[:MAX_SOURCE_CHARS]
                        added += 1
                    else:
                        st.warning("No readable text found at that link.")
                except AppError as e:
                    st.error(str(e))
            if pasted.strip():
                name = pasted_title.strip() or f"Pasted text {len(st.session_state.sources) + 1}"
                st.session_state.sources[name] = pasted.strip()[:MAX_SOURCE_CHARS]
                added += 1
        if added:
            st.success(f"Added {added} source(s).")
            st.rerun()

if st.session_state.sources:
    for name, text in list(st.session_state.sources.items()):
        c1, c2 = st.columns([8, 1])
        c1.checkbox(f"{name}  \u00B7  {len(text):,} chars", value=True, key=f"use_{name}")
        c2.button("\U0001F5D1", key=f"rm_{name}", on_click=remove_source, args=(name,), help="Remove source")
else:
    st.info("No sources yet - add some above. You can still chat and build roadmaps from general knowledge.")

# ---- Tabs -------------------------------------------------------------------
tab_chat, tab_sum, tab_road, tab_notes, tab_quiz, tab_audio, tab_report = st.tabs(
    ["\U0001F4AC Chat", "\U0001F4DD Summary & Review", "\U0001F5FA\uFE0F Roadmap", "\U0001F5D2\uFE0F Notes",
     "\u2753 Quiz", "\U0001F3A7 Audio", "\U0001F4C4 Report"])

# Chat ------------------------------------------------------------------------
with tab_chat:
    for m in st.session_state.chat:
        with st.chat_message(m["role"]):
            st.markdown(m["content"])
    question = st.chat_input("Ask anything about your sources (or anything else)...")
    if question:
        with st.chat_message("user"):
            st.markdown(question)
        with st.chat_message("assistant"):
            with guard():
                prev = [m["content"] for m in st.session_state.chat if m["role"] == "user"][-1:]
                ctx = chat_context(" ".join(prev + [question]))
                if ctx and strict:
                    rule = ("Answer ONLY from the sources below. If the answer is not in them, say "
                            "\"I couldn't find that in your sources.\" Cite source names in [brackets].")
                elif ctx:
                    rule = ("Prefer the sources below and cite source names in [brackets]. If they don't cover the "
                            "question, answer from general knowledge and clearly say it is not from the sources.")
                else:
                    rule = "No sources are loaded; answer helpfully from general knowledge."
                history = [{"role": m["role"], "content": m["content"]} for m in st.session_state.chat[-6:]]
                user_msg = f"SOURCES:\n{ctx}\n\nQUESTION: {question}" if ctx else question
                with st.spinner("Thinking..."):
                    answer = llm(system(rule), user_msg, model=model, max_tokens=1500, history=history)
                st.markdown(answer)
                st.session_state.chat += [{"role": "user", "content": question},
                                          {"role": "assistant", "content": answer}]
    if st.session_state.chat and st.button("Clear chat"):
        st.session_state.chat = []
        st.rerun()

# Summary ---------------------------------------------------------------------
SUMMARY_STYLES = {
    "Short summary (TL;DR)": "Write a TL;DR under 150 words, then 5 key takeaways.",
    "Detailed summary": "Write a detailed, well-organised summary with a heading for each major topic.",
    "Lecture review": ("Write a lecture review: learning objectives, main concepts explained clearly, key definitions, "
                       "worked examples, common mistakes, and 5 self-check questions at the end."),
    "Key concepts & glossary": "List the key concepts with clear explanations, then a glossary of important terms.",
    "Exam cram sheet": "Write a one-page exam cram sheet: must-know facts, formulas/rules, mnemonics, likely exam questions.",
    "Explain like I'm 12": "Explain the material in very simple language with friendly analogies.",
}
with tab_sum:
    style = st.selectbox("Style", list(SUMMARY_STYLES), key="sum_style")
    if st.button("Generate summary", key="btn_sum", type="primary"):
        with guard():
            ctx = get_context()
            with st.spinner("Writing..."):
                st.session_state.outputs["summary"] = llm(
                    system("Use ONLY the sources provided."),
                    f"{SUMMARY_STYLES[style]}\n\nSOURCES:\n{ctx}", model=model, max_tokens=3000)
    show_output("summary", "summary")

# Roadmap ---------------------------------------------------------------------
with tab_road:
    goal = st.text_input("Learning goal / topic", key="road_goal",
                         placeholder="e.g. Pass my Network Security exam / Learn digital forensics")
    c1, c2, c3 = st.columns(3)
    timeframe = c1.selectbox("Timeframe", ["2 weeks", "1 month", "3 months", "6 months"], index=1, key="road_time")
    level = c2.selectbox("Current level", ["Beginner", "Intermediate", "Advanced"], key="road_level")
    hours = c3.number_input("Hours per week", 1, 60, 8, key="road_hours")
    if st.button("Create roadmap", key="btn_road", type="primary"):
        with guard():
            ctx = get_context(optional=True)
            if not ctx and not goal.strip():
                raise AppError("Add sources or describe a learning goal.")
            with st.spinner("Planning..."):
                prompt = (f"Create a practical learning roadmap.\nGoal: {goal or 'Master the material in the sources'}\n"
                          f"Timeframe: {timeframe}\nLevel: {level}\nTime available: {hours} hours/week.\n"
                          "Include: phases with week-by-week plan, topics, milestones, practice tasks, and how to "
                          "measure progress.")
                if ctx:
                    prompt += f"\nBase the topics on these sources:\n{ctx}"
                st.session_state.outputs["roadmap"] = llm(system(), prompt, model=model, max_tokens=3000)
    show_output("roadmap", "roadmap")

# Notes -----------------------------------------------------------------------
NOTE_STYLES = {
    "Structured outline": "Make a hierarchical outline with headings and bullet points.",
    "Cornell notes": "Use Cornell format: a Cues/Questions list, Notes section, and a Summary for each major topic.",
    "Flashcard-style Q&A": "Write Q&A pairs (Q: ... / A: ...) covering every important fact.",
    "Mind map (nested bullets)": "Create a mind map as nested bullets with the central topic at the top.",
    "Study guide with examples": "Write a study guide with explanations, examples and tips for each topic.",
}
with tab_notes:
    n_style = st.selectbox("Note style", list(NOTE_STYLES), key="note_style")
    focus = st.text_input("Focus on (optional)", key="note_focus", placeholder="e.g. chapter 3, encryption")
    if st.button("Make notes", key="btn_notes", type="primary"):
        with guard():
            ctx = get_context()
            with st.spinner("Taking notes..."):
                st.session_state.outputs["notes"] = llm(
                    system("Use ONLY the sources provided."),
                    f"{NOTE_STYLES[n_style]}\n{('Focus on: ' + focus) if focus else ''}\n\nSOURCES:\n{ctx}",
                    model=model, max_tokens=3000)
    show_output("notes", "notes")

# Quiz ------------------------------------------------------------------------
with tab_quiz:
    c1, c2, c3 = st.columns(3)
    n_q = c1.slider("Questions", 3, 15, 5, key="quiz_n")
    diff = c2.selectbox("Difficulty", ["Easy", "Medium", "Hard"], index=1, key="quiz_diff")
    has_notes = bool(st.session_state.outputs.get("notes"))
    quiz_src = c3.radio("Make quiz from", ["My notes", "Sources"] if has_notes else ["Sources"], key="quiz_src")
    if st.button("Generate quiz", key="btn_quiz", type="primary"):
        with guard():
            material = st.session_state.outputs["notes"] if quiz_src == "My notes" else get_context()
            with st.spinner("Writing questions..."):
                raw = llm(
                    system("Return ONLY valid JSON, with no extra text."),
                    f"Create {n_q} {diff.lower()} multiple-choice questions from the material below. Each has exactly "
                    "4 options and one correct answer. Use this JSON shape: "
                    '{"questions":[{"question":"...","options":["...","...","...","..."],'
                    '"answer_index":0,"explanation":"..."}]}\n'
                    "(answer_index is the 0-based index of the correct option.) Write the JSON values in "
                    f"{lang_name}.\n\nMATERIAL:\n{material}",
                    model=model, temperature=0.3, max_tokens=3000, json_mode=True)
                quiz = normalise_quiz(parse_json(raw))
            for k in [k for k in st.session_state.keys() if str(k).startswith("quiz_q")]:
                del st.session_state[k]
            st.session_state.quiz, st.session_state.quiz_done = quiz, False
    quiz = st.session_state.quiz
    if quiz:
        with st.form("quiz_form"):
            for i, q in enumerate(quiz):
                st.markdown(f"**Q{i + 1}. {q['question']}**")
                st.radio("Choose one", q["options"], index=None, key=f"quiz_q{i}", label_visibility="collapsed")
            submitted = st.form_submit_button("Submit answers", type="primary")
        if submitted:
            st.session_state.quiz_done = True
        if st.session_state.quiz_done:
            score = 0
            for i, q in enumerate(quiz):
                right = q["options"][q["answer_index"]]
                chosen = st.session_state.get(f"quiz_q{i}")
                if chosen == right:
                    score += 1
                    st.success(f"Q{i + 1}: Correct - {right}")
                else:
                    st.error(f"Q{i + 1}: Your answer: {chosen or 'no answer'}  \u2192  Correct: {right}")
                if q["explanation"]:
                    st.caption(q["explanation"])
            st.subheader(f"Score: {score} / {len(quiz)}")
        st.download_button("\u2B07\uFE0F Download quiz with answers", quiz_to_md(quiz), file_name="quiz.md",
                           mime="text/markdown", key="dl_quiz")

# Audio -----------------------------------------------------------------------
with tab_audio:
    c1, c2 = st.columns(2)
    a_style = c1.selectbox("Style", ["Narrated summary", "Lecture-style explanation", "Quick revision brief"],
                           key="audio_style")
    minutes = c2.select_slider("Length (minutes)", [1, 2, 3, 5, 8], value=3, key="audio_min")
    if st.button("Generate audio overview", key="btn_audio", type="primary"):
        with guard():
            ctx = get_context()
            words = minutes * 150
            with st.spinner("Writing the script..."):
                script = llm(
                    system("Use ONLY the sources provided. Output plain spoken text: no headings, bullets, "
                           "emojis or markdown."),
                    f"Write a {a_style.lower()} to be read aloud, about {words} words. Start with a short hook, "
                    f"explain the key ideas clearly, and end with a brief recap.\n\nSOURCES:\n{ctx}",
                    model=model, max_tokens=min(4000, words * 2 + 200))
            st.session_state.audio = {"script": script, "mp3": None}
            with st.spinner("Converting to speech..."):
                try:
                    st.session_state.audio["mp3"] = make_audio(script, lang_code)
                except AppError as e:
                    st.error(str(e))
    audio = st.session_state.audio
    if audio:
        if audio["mp3"]:
            st.audio(audio["mp3"], format="audio/mp3")
            st.download_button("\u2B07\uFE0F Download MP3", audio["mp3"], file_name="overview.mp3",
                               mime="audio/mpeg", key="dl_mp3")
        with st.expander("Script", expanded=not audio["mp3"]):
            st.write(audio["script"])

# Report ----------------------------------------------------------------------
with tab_report:
    r_type = st.selectbox("Report type", ["Study report", "Executive summary report", "Research-style report",
                                          "Technical / lab report"], key="rep_type")
    r_title = st.text_input("Title (optional)", key="rep_title")
    r_extra = st.text_area("Extra instructions (optional)", key="rep_extra", height=80,
                           placeholder="e.g. include a conclusion, keep it under 800 words")
    use_notes = st.checkbox("Also use my generated notes", value=True, key="rep_notes") \
        if st.session_state.outputs.get("notes") else False
    if st.button("Generate report", key="btn_report", type="primary"):
        with guard():
            ctx = get_context()
            if use_notes:
                ctx += "\n\n### MY NOTES\n" + st.session_state.outputs["notes"]
            with st.spinner("Writing the report..."):
                st.session_state.outputs["report"] = llm(
                    system("Use ONLY the sources provided."),
                    f"Write a {r_type.lower()}{(' titled ' + r_title) if r_title else ''} with an introduction, "
                    f"well-structured body sections, key findings and a conclusion. {r_extra}\n\nSOURCES:\n{ctx}",
                    model=model, max_tokens=3500)
    show_output("report", "report")
