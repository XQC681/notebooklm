# 📓 NoteDeck — Smart Summaries & Presentation Maker

A small NotebookLM-style app. Upload your documents (or paste text) and NoteDeck will:

- **Smart Summary** – TL;DR, detailed summary, key points, briefing doc, study guide, FAQ or outline, in short/medium/long length.
- **Presentation Maker** – builds a ready-to-edit **PowerPoint (.pptx)** with a title slide, content slides, speaker notes and 5 design themes.

Built with **Streamlit** (UI) and **Google Gemini Flash** (AI). Answers are generated only from the sources you provide.

## Features

- Sources: PDF, DOCX, PPTX, TXT, MD, plus pasted text. Multiple files are combined.
- Output language: English, Urdu, Roman Urdu, Hindi, Arabic, Spanish, French, German, Chinese.
- Choose audience, tone, number of slides (4-20) and theme.
- Download the summary as Markdown and the deck as `.pptx`.

## Project files

```
app.py            # the whole app
requirements.txt  # Python dependencies
README.md         # this file
```

## Run locally

1. Install Python 3.10+.
2. In the project folder:
   ```bash
   pip install -r requirements.txt
   streamlit run app.py
   ```
3. Get a free API key at <https://aistudio.google.com/app/apikey> and paste it in the sidebar.

Optional: put the key in `.streamlit/secrets.toml` so you don't have to paste it every time:

```toml
GEMINI_API_KEY = "your-key-here"
GEMINI_MODEL = "gemini-2.5-flash"   # optional
```

> Never upload `secrets.toml` to GitHub.

## Push to GitHub (using the website, no Git needed)

1. Sign in at <https://github.com> and click **+ → New repository**.
2. Name it (e.g. `notedeck`), choose **Public**, leave the other options untouched, then click **Create repository**.
3. On the empty repo page click **uploading an existing file**.
4. Drag in `app.py`, `requirements.txt` and `README.md` (they must be in the repo root, not in a sub-folder).
5. Click **Commit changes**.

## Deploy on Streamlit Community Cloud

1. Go to <https://share.streamlit.io> and sign in with GitHub.
2. Click **Create app → Deploy a public app from GitHub**.
3. Choose your repository, branch `main`, and main file path `app.py`.
4. Click **Advanced settings**, pick Python 3.11 or 3.12, and paste in **Secrets**:
   ```toml
   GEMINI_API_KEY = "your-key-here"
   ```
   (Leave this empty if you want every visitor to enter their own key in the sidebar. If you add your key, anyone using the public app spends **your** quota.)
5. Click **Deploy**. The first build takes a few minutes. Updating a file on GitHub redeploys automatically.

## Troubleshooting

| Problem | Fix |
|---|---|
| "Model ... was not found" | Google renamed/retired the model. Type a current Gemini Flash model name in the sidebar (see Google AI Studio), or set `GEMINI_MODEL` in secrets. |
| "Rate limit or quota reached" | Free keys have low limits. Wait a minute and retry. |
| "No readable text found" | The PDF is a scan/image. Run OCR first or paste the text. |
| `ModuleNotFoundError` on deploy | Make sure `requirements.txt` is in the repo root and spelled exactly. |
| Urdu/Arabic slides look odd | Slides are set right-to-left; open in PowerPoint with an Urdu-capable font installed. |

## Limits

- Only the first ~300,000 characters of your sources are used.
- AI can make mistakes; check important facts and numbers against the originals.
