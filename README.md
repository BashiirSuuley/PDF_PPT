# 📄 → 📊 PDF to PowerPoint — AI Converter

Upload any PDF → AI reads every page → Beautiful professional `.pptx` downloaded instantly.

## Deploy (Free — Streamlit Cloud)
Upload these 4 files to GitHub, then deploy at [share.streamlit.io](https://share.streamlit.io):
- `app.py` — main app
- `requirements.txt` — Python packages
- `packages.txt` — installs Node.js on Streamlit Cloud
- `README.md`

**Main file path:** `app.py`

## Features
- 🧠 Claude AI reads every page — real data only, no hallucination
- 🎨 8 professional themes
- 📈 Auto bar/line/pie charts from PDF data
- 🃏 6 slide types: title, bullets, two-column, stat callouts, quotes, conclusion
- ⬇️ Real `.pptx` download (works in PowerPoint, Google Slides, LibreOffice)

## Run Locally
```bash
# Install Node.js from https://nodejs.org first
npm install -g pptxgenjs
pip install streamlit anthropic
streamlit run app.py
```
