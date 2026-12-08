# Obsidian-Note-AI

# 🧠 NexusNote AI — Next-Gen AI Research & Study Workspace

**NexusNote AI** is a mobile-responsive, source-grounded AI research workspace inspired by Google NotebookLM—upgraded with **Folders & Tags**, **Cross-Notebook Global Search**, **Multi-Source Contradiction Detection**, **Auto-Generated `.pptx` Decks**, **Audio Podcast Overviews**, and **Interactive Study Flashcards & Quizzes**.

Built with **Streamlit** and powered by **OpenRouter**.

---

## ✨ Features

* **📁 Folder & Tag Organization:** Organize notebooks into custom folders (e.g., *Cybersecurity*, *Research*, *Exams*) instead of a flat list.
* **📥 Multi-Format Ingestion:** Upload `.pdf`, `.docx`, `.pptx`, `.txt`, `.md`, paste raw notes, or extract text from public web URLs. Toggle individual sources on/off at any time.
* **💬 Source-Grounded Chat & Global Search:** Ask questions strictly grounded in your active sources with `[S1]`, `[S2]` citations, custom AI personas, and a **Global Search** mode that searches across *all* your notebooks simultaneously.
* **🎙️ AI Studio (Audio, Slides, Mind Maps & Fact-Check):**
  * **Two-Host Audio Podcast:** Generates a natural dialogue script and synthesizes a downloadable `.mp3` audio overview.
  * **Slide Deck Generator:** Builds a structured presentation and exports a real `.pptx` PowerPoint file.
  * **Interactive Mind Map:** Renders a visual concept graph connecting themes across your documents.
  * **Contradiction & Fact-Check Matrix:** Scans multiple sources to detect conflicting numbers, dates, or claims.
* **🎓 Active Study Lab:** Interactive flashcards with mastery tracking (`Got It` / `Missed It`) and auto-graded quizzes with detailed explanations.
* **📱 Mobile-First Glassmorphic UI:** Custom CSS animations, responsive grids, and touch-friendly controls engineered for both desktop and mobile browsers.

---

## 🚀 Deploy on Streamlit Community Cloud (Step-by-Step)

**NexusNote AI** is a high-contrast, mobile-responsive AI research workspace modeled after Google NotebookLM—upgraded with **Folders & Tags**, **YouTube Transcripts**, **Handwritten Note Vision OCR**, **Deep Topic Research**, **Interactive Audio Podcasts**, **PowerPoint `.pptx` Export**, **Contradiction Detection**, and **JSON Workspace Backup**.

## Repository Structure
* `.streamlit/config.toml` — Enforces native dark theme & high-contrast bright typography.
* `app.py` — Complete Streamlit application powered by OpenRouter.
* `requirements.txt` — Python dependencies.
* `README.md` — Documentation.

2. **Add Your OpenRouter API Key:**
   * Open `app.py` and replace `sk-or-v1-PASTE-YOUR-OPENROUTER-KEY-HERE` on line 24 with your actual OpenRouter API key from [openrouter.ai/keys](https://openrouter.ai/keys).
   * *(Optional Security Tip)*: If using a public GitHub repo, you can instead leave the placeholder in `app.py` and add `OPENROUTER_API_KEY = "sk-or-v1-..."` inside **Streamlit Cloud → App Settings → Secrets**.

3. **Launch on Streamlit Cloud:**
   * Visit [share.streamlit.io](https://share.streamlit.io) and sign in with GitHub.
   * Click **New app**, select your repository, set **Main file path** to `app.py`, and click **Deploy**.
