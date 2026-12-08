import base64
import io
import json
import os
import re
import tempfile
import textwrap
import uuid
from datetime import datetime
from urllib.parse import parse_qs, urlparse

import requests
import speech_recognition as sr
import streamlit as st
from bs4 import BeautifulSoup
from docx import Document
from gtts import gTTS
from moviepy.editor import AudioFileClip, ImageClip, concatenate_videoclips
from openai import OpenAI
from PIL import Image, ImageDraw, ImageFont
from pptx import Presentation
from pptx.util import Pt
from pypdf import PdfReader
from youtube_transcript_api import YouTubeTranscriptApi

# ==============================================================================
# 1. API KEY CONFIGURATION (Backend-embedded with st.secrets / env fallback)
# ==============================================================================
HARDCODED_OPENROUTER_API_KEY = "sk-or-v1-PASTE-YOUR-OPENROUTER-KEY-HERE"


def get_api_key() -> str:
    if (
        HARDCODED_OPENROUTER_API_KEY
        and "PASTE-YOUR-OPENROUTER-KEY" not in HARDCODED_OPENROUTER_API_KEY
    ):
        return HARDCODED_OPENROUTER_API_KEY.strip()
    try:
        if "OPENROUTER_API_KEY" in st.secrets:
            return str(st.secrets["OPENROUTER_API_KEY"]).strip()
    except Exception:
        pass
    return os.environ.get("OPENROUTER_API_KEY", "").strip()


AVAILABLE_MODELS = {
    "Auto Free Router (Best Available)": "openrouter/free",
    "NVIDIA Nemotron 3 Ultra (1M Context • Free)": "nvidia/nemotron-3-ultra-550b-a55b:free",
    "Google Gemma 4 31B (Reasoning • Free)": "google/gemma-4-31b-it:free",
    "NVIDIA Nemotron 3.5 Super VL (Vision + 1M • Free)": "nvidia/nemotron-3.5-super-vl:free",
    "NVIDIA Nemotron 3.5 Lightning (Fast • Free)": "nvidia/nemotron-3.5-lightning:free",
}

VISION_MODEL = "nvidia/nemotron-3.5-super-vl:free"

# ==============================================================================
# 2. PAGE CONFIG & HIGH-CONTRAST GLASSMORPHIC + MOBILE-FIRST CSS
# ==============================================================================
st.set_page_config(
    page_title="NexusNote AI • Research Studio",
    page_icon="🧠",
    layout="wide",
    initial_sidebar_state="collapsed",
)

CUSTOM_CSS = """
<style>
@import url('https://fonts.googleapis.com/css2?family=Inter:wght@400;500;600;700;800&display=swap');

:root {
    --bg-dark: #070b14;
    --card-bg: rgba(17, 25, 40, 0.85);
    --card-border: rgba(99, 102, 241, 0.38);
    --text-bright: #f8fafc;
}

html, body, .stApp, [class*="css"], p, span, div, label, li, h1, h2, h3, h4, h5, h6 {
    font-family: 'Inter', sans-serif;
    color: var(--text-bright) !important;
}

div[data-baseweb="select"] > div,
div[data-baseweb="input"] > div,
textarea, input {
    background-color: #111827 !important;
    color: #f8fafc !important;
    border-color: rgba(129, 140, 248, 0.45) !important;
}

ul[role="listbox"] {
    background-color: #0f172a !important;
    border: 1px solid #38bdf8 !important;
}
ul[role="listbox"] li {
    color: #f8fafc !important;
}
ul[role="listbox"] li:hover {
    background-color: #1e293b !important;
}

section[data-testid="stFileUploaderDropzone"] {
    background-color: rgba(15, 23, 42, 0.9) !important;
    border: 1.5px dashed #38bdf8 !important;
    border-radius: 14px !important;
}
section[data-testid="stFileUploaderDropzone"] * {
    color: #f8fafc !important;
}

details[data-testid="stExpander"] {
    background-color: rgba(15, 23, 42, 0.85) !important;
    border: 1px solid rgba(129, 140, 248, 0.35) !important;
    border-radius: 12px !important;
}
details[data-testid="stExpander"] summary,
details[data-testid="stExpander"] summary * {
    color: #f8fafc !important;
}

.stApp {
    background: radial-gradient(circle at 15% 15%, rgba(99, 102, 241, 0.16), transparent 35%),
                radial-gradient(circle at 85% 20%, rgba(6, 182, 212, 0.14), transparent 35%),
                radial-gradient(circle at 50% 85%, rgba(236, 72, 153, 0.11), transparent 40%),
                #070b14 !important;
    background-attachment: fixed;
}

#MainMenu {visibility: hidden;}
footer {visibility: hidden;}
header[data-testid="stHeader"] {background: transparent;}

@keyframes gradientShift {
    0% { background-position: 0% 50%; }
    50% { background-position: 100% 50%; }
    100% { background-position: 0% 50%; }
}

@keyframes floatPulse {
    0%, 100% { transform: translateY(0px); }
    50% { transform: translateY(-4px); }
}

.hero-box {
    position: relative;
    padding: 1.35rem 1.7rem;
    border-radius: 18px;
    background: linear-gradient(135deg, rgba(15, 23, 42, 0.94), rgba(30, 27, 75, 0.9));
    border: 1px solid rgba(129, 140, 248, 0.45);
    box-shadow: 0 12px 35px rgba(0, 0, 0, 0.5);
    margin-bottom: 1rem;
    overflow: hidden;
}

.hero-box::before {
    content: "";
    position: absolute;
    top: 0; left: 0; right: 0; height: 3px;
    background: linear-gradient(90deg, #6366f1, #06b6d4, #ec4899, #6366f1);
    background-size: 300% 300%;
    animation: gradientShift 6s ease infinite;
}

.hero-title {
    font-size: 1.72rem;
    font-weight: 800;
    background: linear-gradient(90deg, #ffffff, #c7d2fe, #67e8f9);
    -webkit-background-clip: text;
    -webkit-text-fill-color: transparent;
    margin: 0;
}

.hero-sub {
    color: #e2e8f0 !important;
    font-size: 0.92rem;
    margin-top: 0.35rem;
    margin-bottom: 0.75rem;
}

.badge-row {
    display: flex;
    flex-wrap: wrap;
    gap: 0.45rem;
}

.pill-badge {
    display: inline-flex;
    align-items: center;
    gap: 0.3rem;
    padding: 0.25rem 0.7rem;
    border-radius: 999px;
    font-size: 0.76rem;
    font-weight: 600;
    background: rgba(99, 102, 241, 0.24);
    border: 1px solid rgba(165, 180, 252, 0.45);
    color: #e0e7ff !important;
}

.pill-badge.cyan {
    background: rgba(6, 182, 212, 0.22);
    border-color: rgba(103, 232, 249, 0.45);
    color: #cffafe !important;
}

.glass-card {
    background: var(--card-bg);
    backdrop-filter: blur(14px);
    -webkit-backdrop-filter: blur(14px);
    border: 1px solid var(--card-border);
    border-radius: 16px;
    padding: 1rem 1.2rem;
    margin-bottom: 0.85rem;
}

.flashcard-box {
    background: linear-gradient(145deg, rgba(30, 41, 59, 0.95), rgba(15, 23, 42, 0.98));
    border: 1.5px solid rgba(56, 189, 248, 0.55);
    border-radius: 20px;
    padding: 2rem 1.5rem;
    text-align: center;
    min-height: 210px;
    display: flex;
    flex-direction: column;
    justify-content: center;
    align-items: center;
    box-shadow: 0 15px 35px rgba(0,0,0,0.45);
    animation: floatPulse 5s ease-in-out infinite;
    margin: 0.75rem 0 1rem 0;
}

.flashcard-tag {
    font-size: 0.74rem;
    text-transform: uppercase;
    letter-spacing: 0.12em;
    color: #38bdf8 !important;
    font-weight: 700;
    margin-bottom: 0.75rem;
}

.flashcard-text {
    font-size: 1.18rem;
    font-weight: 600;
    line-height: 1.55;
    color: #ffffff !important;
}

.stTabs [data-baseweb="tab-list"] {
    gap: 0.4rem;
    background: rgba(15, 23, 42, 0.88);
    padding: 0.42rem;
    border-radius: 14px;
    border: 1px solid rgba(148, 163, 184, 0.28);
    overflow-x: auto;
    flex-wrap: nowrap;
}

.stTabs [data-baseweb="tab"] {
    border-radius: 10px;
    padding: 0.5rem 0.95rem;
    font-weight: 600;
    font-size: 0.88rem;
    color: #cbd5e1 !important;
    white-space: nowrap;
}

.stTabs [aria-selected="true"] {
    background: linear-gradient(135deg, #4f46e5, #0891b2) !important;
    color: #ffffff !important;
    box-shadow: 0 4px 14px rgba(79, 70, 229, 0.45);
}

.stButton > button, .stDownloadButton > button {
    border-radius: 11px;
    font-weight: 600;
    border: 1px solid rgba(129, 140, 248, 0.45);
    background: linear-gradient(135deg, #4f46e5, #0e7490) !important;
    color: #ffffff !important;
    transition: all 0.2s ease;
}

.stButton > button:hover, .stDownloadButton > button:hover {
    transform: translateY(-1px);
    box-shadow: 0 6px 20px rgba(56, 189, 248, 0.35);
    border-color: #38bdf8;
}

code {
    background-color: #1e293b !important;
    color: #67e8f9 !important;
    padding: 0.15rem 0.4rem;
    border-radius: 6px;
}

@media (max-width: 768px) {
    .block-container {
        padding-top: 0.9rem !important;
        padding-left: 0.7rem !important;
        padding-right: 0.7rem !important;
    }
    .hero-box {
        padding: 1rem 1.05rem;
        border-radius: 14px;
    }
    .hero-title {
        font-size: 1.32rem;
    }
    .hero-sub {
        font-size: 0.82rem;
    }
    .stTabs [data-baseweb="tab"] {
        padding: 0.42rem 0.68rem;
        font-size: 0.78rem;
    }
    .flashcard-box {
        padding: 1.35rem 1rem;
        min-height: 175px;
    }
    .flashcard-text {
        font-size: 1.02rem;
    }
    .stButton > button, .stDownloadButton > button {
        width: 100%;
        min-height: 44px;
    }
}
</style>
"""
st.markdown(CUSTOM_CSS, unsafe_allow_html=True)

# ==============================================================================
# 3. SESSION STATE INITIALIZATION
# ==============================================================================
DEFAULT_SAMPLE_TEXT = """# Zero-Trust Architecture & Modern Network Defense
Zero-Trust Architecture (ZTA) eliminates implicit trust based on network perimeter location. Instead, every access request must be continuously verified using identity, device posture, and least-privilege policies (NIST SP 800-207).

Key Pillars:
1. Identity Verification: Multi-Factor Authentication (MFA) and short-lived cryptographic tokens replace static passwords.
2. Micro-Segmentation: Workloads are isolated into granular security zones so lateral movement by an attacker is blocked.
3. Continuous Telemetry: Real-time endpoint detection and automated policy engines revoke access immediately if anomalous behavior occurs.
4. Comparison Note: Traditional perimeter firewalls assume internal traffic is safe, whereas ZTA treats every internal packet as potentially hostile."""


def init_state():
    if "notebooks" not in st.session_state:
        sample_nb_id = "nb-default-1"
        st.session_state.notebooks = {
            sample_nb_id: {
                "title": "Cybersecurity & Zero-Trust Notes",
                "folder": "University • Core",
                "tags": ["Cybersecurity", "NIST", "Exam Prep"],
                "created": datetime.now().strftime("%Y-%m-%d"),
                "sources": [
                    {
                        "id": "S1",
                        "name": "Zero-Trust_Architecture_Brief.md",
                        "type": "Markdown",
                        "active": True,
                        "content": DEFAULT_SAMPLE_TEXT,
                    }
                ],
                "chat": [],
                "notes": "## Pinned Study Notes\n- Zero-Trust follows **Never Trust, Always Verify** (NIST SP 800-207).\n",
                "studio": {},
                "flashcards": [],
                "fc_index": 0,
                "fc_flipped": False,
                "fc_mastered": [],
                "quiz": [],
            }
        }
        st.session_state.active_nb_id = sample_nb_id

    if "selected_model" not in st.session_state:
        st.session_state.selected_model = list(AVAILABLE_MODELS.values())[0]


init_state()

# ==============================================================================
# 4. PARSING, VOICE TRANSCRIPTION, INFOGRAPHIC & VIDEO GENERATORS
# ==============================================================================
def get_openrouter_client():
    api_key = get_api_key()
    if not api_key:
        return None
    return OpenAI(
        base_url="https://openrouter.ai/api/v1",
        api_key=api_key,
        default_headers={
            "HTTP-Referer": "https://nexusnote-ai.streamlit.app",
            "X-Title": "NexusNote AI Workspace",
        },
    )


def transcribe_mic_audio(audio_bytes: bytes) -> str:
    recognizer = sr.Recognizer()
    try:
        with sr.AudioFile(io.BytesIO(audio_bytes)) as source:
            audio_data = recognizer.record(source)
        return recognizer.recognize_google(audio_data)
    except sr.UnknownValueError:
        return ""
    except Exception as exc:
        return f"[Voice recognition error: {exc}]"


def extract_image_ocr(image_bytes: bytes, filename: str) -> str:
    client = get_openrouter_client()
    if not client:
        return "⚠️ OpenRouter API key required for Vision OCR."
    try:
        img = Image.open(io.BytesIO(image_bytes)).convert("RGB")
        buf = io.BytesIO()
        img.save(buf, format="JPEG", quality=88)
        b64 = base64.b64encode(buf.getvalue()).decode("utf-8")

        resp = client.chat.completions.create(
            model=VISION_MODEL,
            messages=[
                {
                    "role": "user",
                    "content": [
                        {
                            "type": "text",
                            "text": (
                                "Transcribe all handwritten or printed text, diagrams, formulas, and key notes from this image "
                                "accurately into structured Markdown. Preserve headings and bullet points."
                            ),
                        },
                        {
                            "type": "image_url",
                            "image_url": {"url": f"data:image/jpeg;base64,{b64}"},
                        },
                    ],
                }
            ],
            max_tokens=1800,
        )
        return resp.choices[0].message.content.strip()
    except Exception as exc:
        return f"[Vision OCR Error on {filename}: {exc}]"


def extract_text_from_upload(uploaded_file) -> str:
    name = uploaded_file.name.lower()
    raw_bytes = uploaded_file.read()
    try:
        if name.endswith((".png", ".jpg", ".jpeg", ".webp")):
            return extract_image_ocr(raw_bytes, uploaded_file.name)
        elif name.endswith(".pdf"):
            reader = PdfReader(io.BytesIO(raw_bytes))
            pages = []
            for idx, page in enumerate(reader.pages, start=1):
                txt = page.extract_text() or ""
                if txt.strip():
                    pages.append(f"[Page {idx}]\n{txt.strip()}")
            return "\n\n".join(pages)
        elif name.endswith(".docx"):
            doc = Document(io.BytesIO(raw_bytes))
            return "\n".join(p.text for p in doc.paragraphs if p.text.strip())
        elif name.endswith(".pptx"):
            prs = Presentation(io.BytesIO(raw_bytes))
            slides_text = []
            for idx, slide in enumerate(prs.slides, start=1):
                items = []
                for shape in slide.shapes:
                    if hasattr(shape, "text") and shape.text.strip():
                        items.append(shape.text.strip())
                if items:
                    slides_text.append(f"[Slide {idx}]\n" + "\n".join(items))
            return "\n\n".join(slides_text)
        else:
            return raw_bytes.decode("utf-8", errors="ignore")
    except Exception as exc:
        return f"[Error extracting {uploaded_file.name}: {exc}]"


def extract_youtube_transcript(yt_url: str) -> tuple[str, str]:
    parsed = urlparse(yt_url.strip())
    video_id = ""
    if "youtu.be" in parsed.netloc:
        video_id = parsed.path.lstrip("/").split("/")[0]
    elif "youtube.com" in parsed.netloc:
        if parsed.path == "/watch":
            video_id = parse_qs(parsed.query).get("v", [""])[0]
        elif "/shorts/" in parsed.path or "/embed/" in parsed.path:
            video_id = parsed.path.split("/")[2]

    if not video_id:
        raise ValueError("Could not parse YouTube video ID from URL.")

    ytt = YouTubeTranscriptApi()
    transcript_list = ytt.fetch(video_id)
    lines = [entry.text for entry in transcript_list]
    full_text = " ".join(lines)[:28000]
    return video_id, full_text


def fetch_url_text(url: str) -> str:
    headers = {"User-Agent": "Mozilla/5.0 (compatible; NexusNoteAI/1.0)"}
    resp = requests.get(url, headers=headers, timeout=15)
    resp.raise_for_status()
    soup = BeautifulSoup(resp.text, "html.parser")
    for tag in soup(["script", "style", "nav", "footer", "header", "aside"]):
        tag.decompose()
    lines = [line.strip() for line in soup.get_text("\n").splitlines() if line.strip()]
    return "\n".join(lines)[:25000]


def call_openrouter(system_prompt: str, user_prompt: str, temperature: float = 0.35) -> str:
    client = get_openrouter_client()
    if not client:
        return (
            "⚠️ **OpenRouter API Key Missing:** Open `app.py` and paste your key into "
            "`HARDCODED_OPENROUTER_API_KEY` (line 28), or set `OPENROUTER_API_KEY` in Streamlit Secrets."
        )

    fallback_models = [
        st.session_state.selected_model,
        "openrouter/free",
        "nvidia/nemotron-3-ultra-550b-a55b:free",
        "google/gemma-4-31b-it:free",
    ]
    tried = []
    last_error = ""

    for model_id in fallback_models:
        if model_id in tried:
            continue
        tried.append(model_id)
        try:
            completion = client.chat.completions.create(
                model=model_id,
                messages=[
                    {"role": "system", "content": system_prompt},
                    {"role": "user", "content": user_prompt},
                ],
                temperature=temperature,
                max_tokens=2200,
            )
            content = completion.choices[0].message.content
            if content:
                return content.strip()
        except Exception as err:
            last_error = str(err)
            continue

    return f"❌ **OpenRouter Request Failed:** `{last_error}`"


def build_active_context(notebook: dict, max_chars: int = 28000) -> str:
    active_sources = [s for s in notebook["sources"] if s.get("active", True)]
    if not active_sources:
        return ""
    blocks = []
    per_source_limit = max(3000, max_chars // len(active_sources))
    for src in active_sources:
        snippet = src["content"][:per_source_limit]
        blocks.append(f"=== SOURCE [{src['id']}]: {src['name']} ({src['type']}) ===\n{snippet}")
    return "\n\n".join(blocks)


def clean_json_block(raw_text: str):
    match = re.search(r"(\[.*\]|\{.*\})", raw_text, re.DOTALL)
    if not match:
        return None
    try:
        return json.loads(match.group(1))
    except json.JSONDecodeError:
        return None


def _get_font(size: int, bold: bool = False):
    candidates = [
        "/usr/share/fonts/truetype/dejavu/DejaVuSans-Bold.ttf" if bold else "/usr/share/fonts/truetype/dejavu/DejaVuSans.ttf",
        "arialbd.ttf" if bold else "arial.ttf",
    ]
    for path in candidates:
        if os.path.exists(path):
            try:
                return ImageFont.truetype(path, size=size)
            except Exception:
                pass
    return ImageFont.load_default()


def create_infographic_png(info_data: dict, notebook_title: str) -> bytes:
    W, H = 1080, 1480
    img = Image.new("RGB", (W, H), color=(9, 14, 28))
    draw = ImageDraw.Draw(img)

    # Top accent bar & header card
    draw.rectangle([0, 0, W, 14], fill=(56, 189, 248))
    draw.rounded_rectangle([48, 44, W - 48, 250], radius=24, fill=(22, 33, 62), outline=(99, 102, 241), width=3)

    title_font = _get_font(40, bold=True)
    sub_font = _get_font(22, bold=False)
    sec_title_font = _get_font(28, bold=True)
    body_font = _get_font(21, bold=False)
    badge_font = _get_font(18, bold=True)

    main_title = str(info_data.get("headline", notebook_title))[:48]
    subtitle = str(info_data.get("subtitle", "Visual Research Infographic • NexusNote AI"))[:75]

    draw.text((80, 82), main_title, fill=(255, 255, 255), font=title_font)
    draw.text((80, 145), subtitle, fill=(103, 232, 249), font=sub_font)
    draw.text((80, 195), f"SOURCE-GROUNDED SYNTHESIS  •  {datetime.now().strftime('%Y-%m-%d')}", fill=(165, 180, 252), font=badge_font)

    sections = info_data.get("sections", [])[:4]
    accents = [(56, 189, 248), (129, 140, 248), (244, 114, 182), (52, 211, 153)]
    y_cursor = 285
    card_h = 265

    for idx, sec in enumerate(sections):
        accent = accents[idx % len(accents)]
        draw.rounded_rectangle(
            [48, y_cursor, W - 48, y_cursor + card_h],
            radius=20,
            fill=(17, 24, 39),
            outline=accent,
            width=3,
        )
        draw.rounded_rectangle([72, y_cursor + 24, 128, y_cursor + 74], radius=12, fill=accent)
        draw.text((90, y_cursor + 34), f"0{idx + 1}", fill=(9, 14, 28), font=sec_title_font)

        heading = str(sec.get("heading", f"Key Pillar {idx + 1}"))[:44]
        draw.text((150, y_cursor + 32), heading, fill=(248, 250, 252), font=sec_title_font)

        points = sec.get("points", [])[:3]
        py = y_cursor + 92
        for pt in points:
            wrapped = textwrap.fill(f"• {pt}", width=66)
            for line in wrapped.split("\n")[:2]:
                draw.text((76, py), line, fill=(226, 232, 240), font=body_font)
                py += 28
            py += 6

        y_cursor += card_h + 24

    draw.text((48, H - 52), "Generated with NexusNote AI Studio", fill=(148, 163, 184), font=badge_font)

    out = io.BytesIO()
    img.save(out, format="PNG")
    out.seek(0)
    return out.getvalue()


def create_video_overview_mp4(slides_data: list, deck_title: str) -> bytes:
    W, H = 1280, 720
    title_font = _get_font(44, bold=True)
    sub_font = _get_font(26, bold=False)
    bullet_font = _get_font(28, bold=False)
    badge_font = _get_font(20, bold=True)

    all_slides = [
        {
            "title": deck_title,
            "bullets": ["AI Video Overview • Source-Grounded Briefing", "Synthesized by NexusNote AI Studio"],
            "narration": f"Welcome to your AI Video Overview on {deck_title}. Let's walk through the key findings from your sources.",
        }
    ]
    for sl in slides_data[:5]:
        bullets = sl.get("bullets", [])[:3]
        narration = f"{sl.get('title', '')}. " + " ".join(str(b) for b in bullets)
        all_slides.append({"title": sl.get("title", "Key Insight"), "bullets": bullets, "narration": narration})

    clips = []
    temp_files = []
    try:
        for idx, item in enumerate(all_slides):
            img = Image.new("RGB", (W, H), color=(9, 14, 28))
            draw = ImageDraw.Draw(img)
            draw.rectangle([0, 0, W, 12], fill=(56, 189, 248))
            draw.rounded_rectangle([54, 48, W - 54, H - 54], radius=24, fill=(17, 25, 44), outline=(99, 102, 241), width=3)

            draw.text((92, 82), f"SLIDE {idx + 1} OF {len(all_slides)}  •  NEXUSNOTE AI", fill=(56, 189, 248), font=badge_font)
            s_title = textwrap.fill(str(item["title"]), width=38)
            ty = 132
            for tline in s_title.split("\n")[:2]:
                draw.text((92, ty), tline, fill=(255, 255, 255), font=title_font)
                ty += 54

            draw.line([(92, ty + 14), (W - 92, ty + 14)], fill=(56, 189, 248), width=2)
            by = ty + 46
            for b in item["bullets"]:
                wrapped = textwrap.fill(f"▸ {b}", width=58)
                for bline in wrapped.split("\n")[:2]:
                    draw.text((96, by), bline, fill=(226, 232, 240), font=bullet_font)
                    by += 38
                by += 16

            img_tmp = tempfile.NamedTemporaryFile(delete=False, suffix=".png")
            img.save(img_tmp.name, format="PNG")
            img_tmp.close()
            temp_files.append(img_tmp.name)

            aud_tmp = tempfile.NamedTemporaryFile(delete=False, suffix=".mp3")
            tts = gTTS(text=item["narration"][:600], lang="en", slow=False)
            tts.save(aud_tmp.name)
            aud_tmp.close()
            temp_files.append(aud_tmp.name)

            audio_clip = AudioFileClip(aud_tmp.name)
            img_clip = ImageClip(img_tmp.name).set_duration(audio_clip.duration + 0.4).set_audio(audio_clip)
            clips.append(img_clip)

        final_video = concatenate_videoclips(clips, method="compose")
        vid_tmp = tempfile.NamedTemporaryFile(delete=False, suffix=".mp4")
        vid_tmp.close()
        temp_files.append(vid_tmp.name)

        final_video.write_videofile(
            vid_tmp.name,
            fps=12,
            codec="libx264",
            audio_codec="aac",
            logger=None,
        )
        final_video.close()
        for c in clips:
            c.close()

        with open(vid_tmp.name, "rb") as f:
            return f.read()
    finally:
        for p in temp_files:
            try:
                if os.path.exists(p):
                    os.remove(p)
            except Exception:
                pass


def create_pptx_bytes(slides_data: list, deck_title: str) -> bytes:
    prs = Presentation()
    title_slide = prs.slides.add_slide(prs.slide_layouts[0])
    title_slide.shapes.title.text = deck_title
    if len(title_slide.placeholders) > 1:
        title_slide.placeholders[1].text = "Generated by NexusNote AI • Source-Grounded Deck"

    for item in slides_data:
        slide = prs.slides.add_slide(prs.slide_layouts[1])
        slide.shapes.title.text = str(item.get("title", "Slide"))
        tf = slide.placeholders[1].text_frame
        tf.clear()
        bullets = item.get("bullets", [])
        for idx, bullet in enumerate(bullets):
            p = tf.paragraphs[0] if idx == 0 else tf.add_paragraph()
            p.text = str(bullet)
            p.font.size = Pt(18)

    buf = io.BytesIO()
    prs.save(buf)
    buf.seek(0)
    return buf.getvalue()


def generate_mp3_bytes(script_text: str) -> bytes:
    cleaned = re.sub(r"\*\*|\*|#|\[.*?\]", "", script_text)
    tts = gTTS(text=cleaned[:3800], lang="en", slow=False)
    buf = io.BytesIO()
    tts.write_to_fp(buf)
    buf.seek(0)
    return buf.getvalue()


# ==============================================================================
# 5. TOP HERO HEADER & WORKSPACE CONTROL BAR
# ==============================================================================
active_nb = st.session_state.notebooks[st.session_state.active_nb_id]
active_count = sum(1 for s in active_nb["sources"] if s.get("active", True))

st.markdown(
    f"""
    <div class="hero-box">
        <div class="hero-title">🧠 NexusNote AI • Research & Study Studio</div>
        <div class="hero-sub">
            Complete AI Research Workspace: YouTube Transcripts, Vision OCR, Voice Q&A, Video Overviews, Infographics, Slide Decks & Study Lab.
        </div>
        <div class="badge-row">
            <span class="pill-badge">📂 {active_nb['folder']}</span>
            <span class="pill-badge cyan">📘 {active_nb['title']}</span>
            <span class="pill-badge">📄 {active_count}/{len(active_nb['sources'])} Active Sources</span>
            <span class="pill-badge cyan">⚡ 100% Free Stack</span>
        </div>
    </div>
    """,
    unsafe_allow_html=True,
)

ctrl1, ctrl2, ctrl3 = st.columns([2.2, 2.2, 1.3])
with ctrl1:
    nb_ids = list(st.session_state.notebooks.keys())
    selected_nb_id = st.selectbox(
        "Active Notebook",
        options=nb_ids,
        index=nb_ids.index(st.session_state.active_nb_id),
        format_func=lambda x: f"[{st.session_state.notebooks[x]['folder']}] {st.session_state.notebooks[x]['title']}",
        label_visibility="collapsed",
    )
    if selected_nb_id != st.session_state.active_nb_id:
        st.session_state.active_nb_id = selected_nb_id
        st.rerun()

with ctrl2:
    model_label = st.selectbox(
        "AI Model",
        options=list(AVAILABLE_MODELS.keys()),
        index=0,
        label_visibility="collapsed",
    )
    st.session_state.selected_model = AVAILABLE_MODELS[model_label]

with ctrl3:
    with st.popover("➕ New Notebook", use_container_width=True):
        new_title = st.text_input("Notebook Title", placeholder="e.g., Network Security Lab")
        new_folder = st.text_input("Folder Name", value="University • Core")
        new_tags = st.text_input("Tags (comma-separated)", value="Study, Notes")
        if st.button("Create Notebook", use_container_width=True):
            if new_title.strip():
                nid = f"nb-{uuid.uuid4().hex[:6]}"
                st.session_state.notebooks[nid] = {
                    "title": new_title.strip(),
                    "folder": new_folder.strip() or "General",
                    "tags": [t.strip() for t in new_tags.split(",") if t.strip()],
                    "created": datetime.now().strftime("%Y-%m-%d"),
                    "sources": [],
                    "chat": [],
                    "notes": f"## {new_title.strip()} — Notes\n",
                    "studio": {},
                    "flashcards": [],
                    "fc_index": 0,
                    "fc_flipped": False,
                    "fc_mastered": [],
                    "quiz": [],
                }
                st.session_state.active_nb_id = nid
                st.rerun()

active_nb = st.session_state.notebooks[st.session_state.active_nb_id]

# ==============================================================================
# 6. MAIN 5-TAB WORKSPACE
# ==============================================================================
tab_sources, tab_chat, tab_studio, tab_study, tab_notes = st.tabs(
    [
        "📚 Sources & Folders",
        "💬 Voice & Chat",
        "🎬 AI Studio",
        "🎓 Study Lab",
        "📝 Notes & Backup",
    ]
)

# ------------------------------------------------------------------------------
# TAB 1: SOURCES, YOUTUBE, VISION OCR, DEEP RESEARCH & FOLDERS
# ------------------------------------------------------------------------------
with tab_sources:
    col_add, col_list = st.columns([1.15, 1.35], gap="large")

    with col_add:
        st.markdown('<div class="glass-card"><b>📥 Add Knowledge Sources</b></div>', unsafe_allow_html=True)
        ingest_mode = st.radio(
            "Choose Source Type",
            [
                "Upload Files / Handwritten Note Photos",
                "YouTube Video Transcript",
                "Web Article URL",
                "AI Deep Research Report",
                "Paste Raw Text / Lecture Notes",
            ],
            horizontal=False,
        )

        if ingest_mode == "Upload Files / Handwritten Note Photos":
            uploads = st.file_uploader(
                "Drop documents or note images (PNG/JPG OCR supported)",
                type=["pdf", "docx", "pptx", "txt", "md", "csv", "png", "jpg", "jpeg"],
                accept_multiple_files=True,
            )
            if st.button("Import & Extract Sources", use_container_width=True) and uploads:
                with st.spinner("Extracting text & running Vision OCR on images..."):
                    for up in uploads:
                        extracted = extract_text_from_upload(up)
                        sid = f"S{len(active_nb['sources']) + 1}"
                        ext = up.name.split(".")[-1].upper()
                        src_type = "IMAGE OCR" if ext in ["PNG", "JPG", "JPEG"] else ext
                        active_nb["sources"].append(
                            {
                                "id": sid,
                                "name": up.name,
                                "type": src_type,
                                "active": True,
                                "content": extracted,
                            }
                        )
                st.success(f"Imported {len(uploads)} source(s)!")
                st.rerun()

        elif ingest_mode == "YouTube Video Transcript":
            yt_input = st.text_input("YouTube Video URL", placeholder="https://www.youtube.com/watch?v=...")
            if st.button("Fetch YouTube Transcript", use_container_width=True) and yt_input.strip():
                with st.spinner("Pulling YouTube video captions..."):
                    try:
                        vid_id, yt_text = extract_youtube_transcript(yt_input)
                        sid = f"S{len(active_nb['sources']) + 1}"
                        active_nb["sources"].append(
                            {
                                "id": sid,
                                "name": f"YouTube_{vid_id}",
                                "type": "YOUTUBE",
                                "active": True,
                                "content": yt_text,
                            }
                        )
                        st.success("YouTube transcript added!")
                        st.rerun()
                    except Exception as e:
                        st.error(f"Could not fetch captions: {e}")

        elif ingest_mode == "Web Article URL":
            url_input = st.text_input("Public Webpage URL", placeholder="https://en.wikipedia.org/wiki/Zero_trust_security_model")
            if st.button("Fetch & Add Webpage", use_container_width=True) and url_input.strip():
                with st.spinner("Extracting clean article text..."):
                    try:
                        web_txt = fetch_url_text(url_input.strip())
                        sid = f"S{len(active_nb['sources']) + 1}"
                        active_nb["sources"].append(
                            {
                                "id": sid,
                                "name": url_input.strip()[:55],
                                "type": "WEB",
                                "active": True,
                                "content": web_txt,
                            }
                        )
                        st.success("Webpage imported!")
                        st.rerun()
                    except Exception as e:
                        st.error(f"Could not fetch URL: {e}")

        elif ingest_mode == "AI Deep Research Report":
            research_topic = st.text_input("Research Topic / Question", placeholder="e.g., Post-Quantum Cryptography Standards NIST 2026")
            if st.button("Run Deep Research & Add as Source", use_container_width=True) and research_topic.strip():
                with st.spinner("Synthesizing multi-angle research dossier..."):
                    dossier = call_openrouter(
                        "You are an autonomous Deep Research Agent. Produce a comprehensive, structured technical research briefing "
                        "covering historical context, core mechanisms, standards/frameworks, real-world trade-offs, and open challenges.",
                        f"Research Topic: {research_topic.strip()}",
                    )
                    sid = f"S{len(active_nb['sources']) + 1}"
                    active_nb["sources"].append(
                        {
                            "id": sid,
                            "name": f"Research: {research_topic.strip()[:42]}",
                            "type": "DEEP RESEARCH",
                            "active": True,
                            "content": dossier,
                        }
                    )
                    st.success("Deep Research report added to your sources!")
                    st.rerun()

        else:
            paste_title = st.text_input("Note Title", placeholder="Lecture 04: Cryptography Basics")
            paste_body = st.text_area("Paste Notes or Transcript", height=160)
            if st.button("Save Text as Source", use_container_width=True) and paste_body.strip():
                sid = f"S{len(active_nb['sources']) + 1}"
                active_nb["sources"].append(
                    {
                        "id": sid,
                        "name": paste_title.strip() or f"Manual Note {sid}",
                        "type": "NOTE",
                        "active": True,
                        "content": paste_body.strip(),
                    }
                )
                st.success("Text source added!")
                st.rerun()

    with col_list:
        st.markdown(
            f'<div class="glass-card"><b>🗂️ Active Notebook Sources</b> &nbsp; '
            f'<span style="color:#67e8f9;font-size:0.85rem;">Tags: {", ".join(active_nb.get("tags", [])) or "None"}</span></div>',
            unsafe_allow_html=True,
        )
        if not active_nb["sources"]:
            st.info("No sources yet. Upload a PDF, DOCX, PPTX, handwritten note photo, YouTube link, or URL on the left.")
        else:
            for idx, src in enumerate(active_nb["sources"]):
                c_chk, c_info, c_del = st.columns([0.5, 4.2, 0.7])
                with c_chk:
                    toggled = st.checkbox(
                        "Use",
                        value=src.get("active", True),
                        key=f"chk_{st.session_state.active_nb_id}_{src['id']}",
                        label_visibility="collapsed",
                    )
                    src["active"] = toggled
                with c_info:
                    word_count = len(src["content"].split())
                    st.markdown(
                        f"**`[{src['id']}]` {src['name']}**  \n"
                        f"<span style='color:#cbd5e1;font-size:0.82rem;'>Format: {src['type']} • ~{word_count:,} words</span>",
                        unsafe_allow_html=True,
                    )
                with c_del:
                    if st.button("🗑️", key=f"del_{st.session_state.active_nb_id}_{idx}"):
                        active_nb["sources"].pop(idx)
                        st.rerun()

                with st.expander(f"Preview [{src['id']}]"):
                    st.text(src["content"][:1500] + ("..." if len(src["content"]) > 1500 else ""))

# ------------------------------------------------------------------------------
# TAB 2: VOICE + TEXT SOURCE-GROUNDED CHAT & GLOBAL SEARCH
# ------------------------------------------------------------------------------
with tab_chat:
    opt1, opt2, opt3 = st.columns([1.4, 1.4, 1.0])
    with opt1:
        search_scope = st.selectbox(
            "Search Scope",
            ["Current Notebook Only", "🌐 Global Search (All Notebooks)"],
        )
    with opt2:
        persona = st.selectbox(
            "AI Persona",
            [
                "Precise Research Analyst",
                "Strict University Tutor",
                "Executive Briefing Summarizer",
                "Exam Question Predictor",
            ],
        )
    with opt3:
        if st.button("🧹 Clear Chat", use_container_width=True):
            active_nb["chat"] = []
            st.rerun()

    # Voice Input Bar (Free Microphone Recording)
    mic_audio = st.audio_input("🎙️ Speak a question (or type below)")
    voice_prompt = ""
    if mic_audio is not None:
        audio_bytes = mic_audio.getvalue()
        audio_hash = hash(audio_bytes)
        if st.session_state.get("last_chat_audio_hash") != audio_hash:
            st.session_state["last_chat_audio_hash"] = audio_hash
            with st.spinner("Transcribing your voice..."):
                voice_prompt = transcribe_mic_audio(audio_bytes)

    for msg_idx, msg in enumerate(active_nb["chat"]):
        with st.chat_message(msg["role"]):
            st.markdown(msg["content"])
            if msg["role"] == "assistant":
                if st.button("📌 Pin to Notes", key=f"pin_chat_{msg_idx}"):
                    active_nb["notes"] += f"\n\n### Pinned Insight ({datetime.now().strftime('%H:%M')})\n{msg['content']}\n"
                    st.toast("Pinned to Notes tab!")

    typed_query = st.chat_input("Ask anything grounded in your sources...")
    user_query = voice_prompt if voice_prompt else typed_query

    if user_query:
        active_nb["chat"].append({"role": "user", "content": user_query})
        with st.chat_message("user"):
            st.markdown(user_query)

        if search_scope == "Current Notebook Only":
            context_blob = build_active_context(active_nb)
        else:
            all_blocks = []
            for nid, nb_obj in st.session_state.notebooks.items():
                nb_ctx = build_active_context(nb_obj, max_chars=9000)
                if nb_ctx:
                    all_blocks.append(f"*** NOTEBOOK: {nb_obj['title']} (Folder: {nb_obj['folder']}) ***\n{nb_ctx}")
            context_blob = "\n\n".join(all_blocks)

        with st.chat_message("assistant"):
            if not context_blob.strip():
                reply = "⚠️ No active sources found. Enable or upload at least one source in **Tab 1** first."
                st.markdown(reply)
            else:
                sys_prompt = (
                    f"You are NexusNote AI acting as a {persona}. "
                    "Answer strictly using the provided numbered sources. "
                    "Cite exact sources inline like [S1], [S2] after claims. "
                    "If the sources do not contain the answer, explicitly state what is missing."
                )
                with st.spinner("Synthesizing grounded response with citations..."):
                    reply = call_openrouter(
                        sys_prompt,
                        f"SOURCES:\n{context_blob}\n\nUSER QUESTION:\n{user_query}",
                    )
                st.markdown(reply)

        active_nb["chat"].append({"role": "assistant", "content": reply})

# ------------------------------------------------------------------------------
# TAB 3: AI STUDIO (PODCAST + VOICE Q&A, VIDEO MP4, INFOGRAPHIC, PPTX, MIND MAP)
# ------------------------------------------------------------------------------
with tab_studio:
    st.markdown(
        '<div class="glass-card"><b>🎬 AI Content & Multimedia Studio (100% Free)</b> — Generate Video Overviews (.mp4), Visual Infographics (.png), Interactive Podcasts, PowerPoint Decks (.pptx), Mind Maps & Fact-Check Matrices.</div>',
        unsafe_allow_html=True,
    )

    s_col1, s_col2, s_col3, s_col4 = st.columns(4)
    with s_col1:
        gen_podcast = st.button("🎙️ Audio Podcast", use_container_width=True)
        gen_mindmap = st.button("🕸️ Mind Map", use_container_width=True)
    with s_col2:
        gen_video = st.button("🎥 Video Overview (.mp4)", use_container_width=True)
        gen_guide = st.button("📘 Study Guide", use_container_width=True)
    with s_col3:
        gen_infographic = st.button("🖼️ Infographic (.png)", use_container_width=True)
        gen_table = st.button("📋 Data Table", use_container_width=True)
    with s_col4:
        gen_slides = st.button("📊 Slide Deck (.pptx)", use_container_width=True)
        gen_conflicts = st.button("⚖️ Fact-Check Matrix", use_container_width=True)

    context_data = build_active_context(active_nb)

    if gen_podcast:
        if not context_data:
            st.warning("Please activate at least one source first.")
        else:
            with st.spinner("Writing podcast script & synthesizing audio..."):
                script = call_openrouter(
                    "Write an engaging, realistic 2-host podcast script between Alex (curious host) and Maya (domain expert) "
                    "discussing the key insights, debates, and takeaways from the sources. Keep it ~450 words.",
                    context_data,
                )
                active_nb["studio"]["podcast_script"] = script
                try:
                    active_nb["studio"]["podcast_mp3"] = generate_mp3_bytes(script)
                except Exception as audio_err:
                    active_nb["studio"]["podcast_audio_err"] = str(audio_err)

    if gen_video:
        if not context_data:
            st.warning("Please activate at least one source first.")
        else:
            with st.spinner("Rendering AI Video Overview (.mp4 with slides + voiceover)..."):
                raw_vslides = call_openrouter(
                    'Generate 4 concise educational video slides from the sources. Return ONLY valid JSON: '
                    '[{"title": "Slide Title", "bullets": ["Short point 1", "Short point 2"]}]',
                    context_data,
                )
                v_parsed = clean_json_block(raw_vslides)
                if v_parsed and isinstance(v_parsed, list):
                    try:
                        active_nb["studio"]["video_mp4"] = create_video_overview_mp4(v_parsed, active_nb["title"])
                    except Exception as vid_err:
                        st.error(f"Video rendering error: {vid_err}")

    if gen_infographic:
        if not context_data:
            st.warning("Please activate at least one source first.")
        else:
            with st.spinner("Designing high-resolution visual infographic..."):
                raw_info = call_openrouter(
                    "Summarize the sources into a structured 4-section visual infographic. Return ONLY valid JSON: "
                    '{"headline": "Main Title", "subtitle": "One-line summary", '
                    '"sections": [{"heading": "Section 1", "points": ["Point A", "Point B"]}]}',
                    context_data,
                )
                info_parsed = clean_json_block(raw_info)
                if info_parsed and isinstance(info_parsed, dict):
                    active_nb["studio"]["infographic_png"] = create_infographic_png(info_parsed, active_nb["title"])

    if gen_slides:
        if not context_data:
            st.warning("Please activate at least one source first.")
        else:
            with st.spinner("Designing presentation slides..."):
                raw_slides = call_openrouter(
                    'Generate a 6-slide presentation from the sources. Return ONLY valid JSON as a list of objects: '
                    '[{"title": "Slide Title", "bullets": ["Point 1", "Point 2", "Point 3"]}]',
                    context_data,
                )
                parsed = clean_json_block(raw_slides)
                if parsed and isinstance(parsed, list):
                    active_nb["studio"]["slides_json"] = parsed
                    active_nb["studio"]["pptx_bytes"] = create_pptx_bytes(parsed, active_nb["title"])

    if gen_mindmap:
        if not context_data:
            st.warning("Please activate at least one source first.")
        else:
            with st.spinner("Mapping entity & concept relationships..."):
                dot_code = call_openrouter(
                    "Generate a clean Graphviz DOT digraph showing the central theme and 8-12 connected sub-concepts from the sources. "
                    'Use dark-friendly styling: bgcolor="transparent", node [style="rounded,filled", fillcolor="#1e293b", fontcolor="#f8fafc", color="#38bdf8", shape=box]; '
                    'edge [color="#818cf8"]; Return ONLY raw DOT code starting with `digraph G {`.',
                    context_data,
                )
                dot_clean = re.sub(r"```dot|```graphviz|```", "", dot_code).strip()
                active_nb["studio"]["mindmap_dot"] = dot_clean

    if gen_guide:
        if not context_data:
            st.warning("Please activate at least one source first.")
        else:
            with st.spinner("Compiling structured Study Guide & Executive Briefing..."):
                guide_md = call_openrouter(
                    "Create a comprehensive Study Guide & Executive Briefing from the sources with: "
                    "1) Executive Summary, 2) Core Concepts & Definitions, 3) Key Formulas/Steps/Rules, and 4) Likely Exam Questions. Cite [S#].",
                    context_data,
                )
                active_nb["studio"]["study_guide_md"] = guide_md

    if gen_table:
        if not context_data:
            st.warning("Please activate at least one source first.")
        else:
            with st.spinner("Extracting structured comparison data table..."):
                table_md = call_openrouter(
                    "Extract all key entities, concepts, metrics, or protocols from the sources into a clean, multi-column Markdown comparison table with [S#] citations.",
                    context_data,
                )
                active_nb["studio"]["data_table_md"] = table_md

    if gen_conflicts:
        if not context_data:
            st.warning("Please activate at least one source first.")
        else:
            with st.spinner("Cross-examining sources for contradictions and gaps..."):
                matrix = call_openrouter(
                    "Analyze all provided sources and output a Markdown table comparing claims, numbers, definitions, or viewpoints across sources [S1], [S2], etc. "
                    "Explicitly highlight any contradictions, methodological differences, or unverified claims.",
                    context_data,
                )
                active_nb["studio"]["conflicts_md"] = matrix

    # Render Saved Studio Outputs
    st.divider()

    if "video_mp4" in active_nb["studio"]:
        st.subheader("🎥 AI Video Overview")
        st.video(active_nb["studio"]["video_mp4"])
        st.download_button(
            "⬇️ Download Video Overview (.mp4)",
            data=active_nb["studio"]["video_mp4"],
            file_name=f"{active_nb['title'].replace(' ', '_')}_overview.mp4",
            mime="video/mp4",
        )

    if "infographic_png" in active_nb["studio"]:
        st.subheader("🖼️ Visual Research Infographic")
        st.image(active_nb["studio"]["infographic_png"], use_container_width=True)
        st.download_button(
            "⬇️ Download Infographic (.png)",
            data=active_nb["studio"]["infographic_png"],
            file_name=f"{active_nb['title'].replace(' ', '_')}_infographic.png",
            mime="image/png",
        )

    if "podcast_script" in active_nb["studio"]:
        st.subheader("🎙️ Audio Overview (AI Podcast + Voice Host Interrupt)")
        if "podcast_mp3" in active_nb["studio"]:
            st.audio(active_nb["studio"]["podcast_mp3"], format="audio/mp3")
            st.download_button(
                "⬇️ Download Podcast MP3",
                data=active_nb["studio"]["podcast_mp3"],
                file_name="nexusnote_podcast.mp3",
                mime="audio/mp3",
            )

        # Voice OR Text Host Interrupt
        host_mic = st.audio_input("🎤 Speak to interrupt Alex & Maya")
        spoken_host_q = ""
        if host_mic is not None:
            hb = host_mic.getvalue()
            if st.session_state.get("last_host_audio") != hash(hb):
                st.session_state["last_host_audio"] = hash(hb)
                with st.spinner("Transcribing your voice question..."):
                    spoken_host_q = transcribe_mic_audio(hb)

        p_q1, p_q2 = st.columns([3, 1])
        with p_q1:
            typed_host_q = st.text_input("✋ Or type your live question for the hosts:", placeholder="Hey Alex & Maya, can you explain that again?")
        with p_q2:
            ask_hosts = st.button("🗣️ Ask Hosts", use_container_width=True)

        final_host_q = spoken_host_q if spoken_host_q else (typed_host_q if ask_hosts else "")
        if final_host_q.strip() and context_data:
            with st.spinner("Alex & Maya are answering your question..."):
                host_reply = call_openrouter(
                    "You are Alex and Maya, the two podcast hosts. The listener just interrupted the episode to ask a question. "
                    "Answer in a natural, conversational 2-host dialogue strictly grounded in the sources [S#]. Keep it ~150 words.",
                    f"SOURCES:\n{context_data}\n\nLISTENER QUESTION:\n{final_host_q}",
                )
                active_nb["studio"]["host_qa_text"] = f"**You asked:** {final_host_q}\n\n{host_reply}"
                try:
                    active_nb["studio"]["host_qa_mp3"] = generate_mp3_bytes(host_reply)
                except Exception:
                    pass

        if "host_qa_text" in active_nb["studio"]:
            st.info(active_nb["studio"]["host_qa_text"])
            if "host_qa_mp3" in active_nb["studio"]:
                st.audio(active_nb["studio"]["host_qa_mp3"], format="audio/mp3")

        with st.expander("Read Full Podcast Transcript", expanded=False):
            st.markdown(active_nb["studio"]["podcast_script"])

    if "slides_json" in active_nb["studio"]:
        st.subheader("📊 Generated Slide Deck")
        if "pptx_bytes" in active_nb["studio"]:
            st.download_button(
                "⬇️ Download PowerPoint (.pptx)",
                data=active_nb["studio"]["pptx_bytes"],
                file_name=f"{active_nb['title'].replace(' ', '_')}.pptx",
                mime="application/vnd.openxmlformats-officedocument.presentationml.presentation",
            )
        for i, sl in enumerate(active_nb["studio"]["slides_json"], start=1):
            st.markdown(
                f"<div class='glass-card'><b>Slide {i}: {sl.get('title')}</b><ul>"
                + "".join(f"<li>{b}</li>" for b in sl.get("bullets", []))
                + "</ul></div>",
                unsafe_allow_html=True,
            )

    if "mindmap_dot" in active_nb["studio"]:
        st.subheader("🕸️ Concept & Entity Mind Map")
        try:
            st.graphviz_chart(active_nb["studio"]["mindmap_dot"], use_container_width=True)
        except Exception:
            st.code(active_nb["studio"]["mindmap_dot"])

    if "study_guide_md" in active_nb["studio"]:
        st.subheader("📘 Study Guide & Executive Briefing")
        st.markdown(active_nb["studio"]["study_guide_md"])

    if "data_table_md" in active_nb["studio"]:
        st.subheader("📋 Structured Data Table")
        st.markdown(active_nb["studio"]["data_table_md"])

    if "conflicts_md" in active_nb["studio"]:
        st.subheader("⚖️ Contradiction & Fact-Check Matrix")
        st.markdown(active_nb["studio"]["conflicts_md"])

# ------------------------------------------------------------------------------
# TAB 4: ACTIVE STUDY LAB (INTERACTIVE FLASHCARDS & AUTO-GRADED QUIZ)
# ------------------------------------------------------------------------------
with tab_study:
    study_mode = st.radio("Choose Study Tool", ["🃏 Interactive Flashcards", "📝 Auto-Graded MCQ Quiz"], horizontal=True)
    context_data = build_active_context(active_nb)

    if study_mode == "🃏 Interactive Flashcards":
        fc_top1, fc_top2 = st.columns([2, 1])
        with fc_top1:
            num_cards = st.slider("Number of Flashcards", 4, 15, 6)
        with fc_top2:
            if st.button("✨ Build Flashcard Deck", use_container_width=True):
                if not context_data:
                    st.warning("Add and activate at least one source first.")
                else:
                    with st.spinner("Generating spaced-repetition flashcards..."):
                        raw_fc = call_openrouter(
                            f"Create {num_cards} high-yield study flashcards from the sources. "
                            'Return ONLY valid JSON: [{"front": "Question or concept", "back": "Concise answer with [S#] citation"}]',
                            context_data,
                        )
                        cards = clean_json_block(raw_fc)
                        if cards and isinstance(cards, list):
                            active_nb["flashcards"] = cards
                            active_nb["fc_index"] = 0
                            active_nb["fc_flipped"] = False
                            active_nb["fc_mastered"] = []
                            st.rerun()

        cards = active_nb.get("flashcards", [])
        if cards:
            idx = active_nb["fc_index"] % len(cards)
            card = cards[idx]
            mastered_list = active_nb.get("fc_mastered", [])
            st.progress(len(mastered_list) / len(cards), text=f"Mastered: {len(mastered_list)}/{len(cards)} cards • Card {idx + 1} of {len(cards)}")

            side_label = "ANSWER / EXPLANATION" if active_nb["fc_flipped"] else "QUESTION / PROMPT (Tap Flip Below)"
            side_text = card.get("back", "") if active_nb["fc_flipped"] else card.get("front", "")

            st.markdown(
                f"""
                <div class="flashcard-box">
                    <div class="flashcard-tag">{side_label}</div>
                    <div class="flashcard-text">{side_text}</div>
                </div>
                """,
                unsafe_allow_html=True,
            )

            b1, b2, b3, b4 = st.columns(4)
            with b1:
                if st.button("⬅️ Prev", use_container_width=True):
                    active_nb["fc_index"] = (idx - 1) % len(cards)
                    active_nb["fc_flipped"] = False
                    st.rerun()
            with b2:
                if st.button("🔄 Flip Card", use_container_width=True):
                    active_nb["fc_flipped"] = not active_nb["fc_flipped"]
                    st.rerun()
            with b3:
                if st.button("✅ Got It!", use_container_width=True):
                    if idx not in mastered_list:
                        mastered_list.append(idx)
                    active_nb["fc_index"] = (idx + 1) % len(cards)
                    active_nb["fc_flipped"] = False
                    st.rerun()
            with b4:
                if st.button("➡️ Next", use_container_width=True):
                    active_nb["fc_index"] = (idx + 1) % len(cards)
                    active_nb["fc_flipped"] = False
                    st.rerun()

    else:
        q_col1, q_col2 = st.columns([2, 1])
        with q_col1:
            q_diff = st.selectbox("Quiz Difficulty", ["Standard University Exam", "Foundational Concepts", "Hard Analytical / Edge Cases"])
        with q_col2:
            if st.button("🎯 Generate 5-Question Quiz", use_container_width=True):
                if not context_data:
                    st.warning("Add and activate at least one source first.")
                else:
                    with st.spinner("Crafting exam-grade multiple-choice questions..."):
                        raw_q = call_openrouter(
                            f"Create 5 multiple-choice questions ({q_diff}) strictly from the sources. "
                            'Return ONLY valid JSON: [{"question": "...", "options": ["A) ...", "B) ...", "C) ...", "D) ..."], "answer": "A) ...", "explanation": "Why this is right with [S#]"}]',
                            context_data,
                        )
                        q_list = clean_json_block(raw_q)
                        if q_list and isinstance(q_list, list):
                            active_nb["quiz"] = q_list
                            st.rerun()

        if active_nb.get("quiz"):
            with st.form("quiz_form"):
                user_answers = {}
                for qi, q_item in enumerate(active_nb["quiz"]):
                    st.markdown(f"**Q{qi + 1}. {q_item.get('question')}**")
                    user_answers[qi] = st.radio(
                        f"Select answer for Q{qi + 1}",
                        options=q_item.get("options", []),
                        key=f"q_radio_{st.session_state.active_nb_id}_{qi}",
                        label_visibility="collapsed",
                    )
                    st.markdown("---")
                submitted = st.form_submit_button("✅ Submit & Grade Quiz", use_container_width=True)

            if submitted:
                score = 0
                for qi, q_item in enumerate(active_nb["quiz"]):
                    correct = q_item.get("answer", "")
                    chosen = user_answers.get(qi, "")
                    if chosen == correct:
                        score += 1
                        st.success(f"Q{qi + 1}: Correct! — {q_item.get('explanation', '')}")
                    else:
                        st.error(f"Q{qi + 1}: Incorrect (You chose `{chosen}`, Correct: `{correct}`) — {q_item.get('explanation', '')}")
                st.metric("Final Quiz Score", f"{score} / {len(active_nb['quiz'])}")

# ------------------------------------------------------------------------------
# TAB 5: RICH NOTES EDITOR, SOURCE PROMOTION & WORKSPACE JSON BACKUP
# ------------------------------------------------------------------------------
with tab_notes:
    st.markdown(
        '<div class="glass-card"><b>📝 Research Scratchpad & Cloud Workspace Backup</b> — Edit notes, promote them into an active source, or save/restore your entire workspace as JSON.</div>',
        unsafe_allow_html=True,
    )
    edited_notes = st.text_area(
        "Markdown Notes Editor",
        value=active_nb.get("notes", ""),
        height=240,
        label_visibility="collapsed",
    )
    active_nb["notes"] = edited_notes

    n1, n2 = st.columns(2)
    with n1:
        if st.button("🔄 Convert Notes into Active Source", use_container_width=True):
            if edited_notes.strip():
                sid = f"S{len(active_nb['sources']) + 1}"
                active_nb["sources"].append(
                    {
                        "id": sid,
                        "name": f"Synthesized_Notes_{sid}.md",
                        "type": "SYNTHESIS",
                        "active": True,
                        "content": edited_notes.strip(),
                    }
                )
                st.success(f"Promoted notes to active source [{sid}]!")
    with n2:
        full_export = (
            f"# {active_nb['title']}\n"
            f"- **Folder:** {active_nb['folder']}\n"
            f"- **Tags:** {', '.join(active_nb.get('tags', []))}\n\n"
            f"---\n\n{edited_notes}\n\n---\n\n## Chat History\n"
            + "\n\n".join(f"**{m['role'].upper()}:** {m['content']}" for m in active_nb["chat"])
        )
        st.download_button(
            "⬇️ Export Notebook Report (.md)",
            data=full_export,
            file_name=f"{active_nb['title'].replace(' ', '_')}_export.md",
            mime="text/markdown",
            use_container_width=True,
        )

    st.divider()
    st.subheader("💾 Save & Restore Full Workspace (.json)")
    b_col1, b_col2 = st.columns(2)
    with b_col1:
        serializable_notebooks = {}
        for k, v in st.session_state.notebooks.items():
            nb_copy = {key: val for key, val in v.items() if key != "studio"}
            nb_copy["studio"] = {
                sk: sv for sk, sv in v.get("studio", {}).items() if not isinstance(sv, bytes)
            }
            serializable_notebooks[k] = nb_copy

        backup_json = json.dumps(
            {
                "active_nb_id": st.session_state.active_nb_id,
                "notebooks": serializable_notebooks,
            },
            indent=2,
        )
        st.download_button(
            "📥 Download Full Workspace Backup (.json)",
            data=backup_json,
            file_name=f"nexusnote_backup_{datetime.now().strftime('%Y%m%d')}.json",
            mime="application/json",
            use_container_width=True,
        )

    with b_col2:
        restore_file = st.file_uploader("Restore Workspace Backup (.json)", type=["json"], label_visibility="collapsed")
        if restore_file is not None:
            try:
                loaded = json.loads(restore_file.read().decode("utf-8"))
                if "notebooks" in loaded and loaded["notebooks"]:
                    st.session_state.notebooks = loaded["notebooks"]
                    st.session_state.active_nb_id = loaded.get("active_nb_id", list(loaded["notebooks"].keys())[0])
                    st.success("Workspace restored successfully!")
                    st.rerun()
            except Exception as err:
                st.error(f"Invalid backup file: {err}")
