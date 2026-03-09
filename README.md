# Book Translator (EN -> TR)

Translate full books from English to Turkish using free/open-source libraries.

## Start Here (5 minutes)

1. Create and activate a virtual environment:

```powershell
python -m venv .venv
.\.venv\Scripts\Activate.ps1
```

2. Install dependencies:

```powershell
pip install -r requirements.txt
```

3. (Optional for GPT backend) create local env file:

```powershell
copy .env.example .env
```

4. Run the app:

```powershell
python .\app.py
```

5. Open `http://127.0.0.1:7861` and start translating or run `DOCX: QA + Proofread only`.

## What it supports

- Input: `.pdf` and `.docx`
- Output: `.docx`
- Translation engine: Argos Translate (offline model, free)
- OCR fallback for scanned PDFs: Tesseract + Poppler (free)
- PDF input now tries Internet Archive OCR text first (if item exists), then falls back to local PDF/OCR
- OCR is text-focused (filters noisy non-text/illustration artifacts)
- Quality agents:
  - OCR Success Agent
  - Turkish Format Agent
  - Turkish Editor Agent (source vs Turkish compare + auto edits)
- Second-pass literary Turkish style polish (local open-source model)
- Final book-specific post-processing: glossary + proper noun lock + dialogue/TDK normalization

## Setup

1. Create virtual environment:

```powershell
python -m venv .venv
.\.venv\Scripts\Activate.ps1
```

2. Install dependencies:

```powershell
pip install -r requirements.txt
```

3. Install OCR tools (for scanned/image-only PDFs):

```powershell
winget install UB-Mannheim.TesseractOCR
winget install oschwartz10612.Poppler
```

The app now auto-detects common Windows install paths. If detection fails, provide paths via CLI flags or UI fields.

## Use (CLI)

```powershell
python .\book_translator.py "C:\Users\pnarb\Downloads\happyprinceother00wild3.pdf" -o ".\happy_prince_tr.docx"
```

The first run downloads the English->Turkish model once.
Also writes a quality report next to output, for example:
`happy_prince_tr_quality_report.txt`
By default, a second-pass style polish rewrites Turkish paragraphs for more fluent book-like prose.

Enable OCR fallback (recommended for scanned PDFs):

```powershell
python .\book_translator.py "C:\Users\pnarb\Downloads\happyprinceother00wild3.pdf" -o ".\happy_prince_tr.docx" --ocr
```

Disable Internet Archive text source and force local extraction:

```powershell
python .\book_translator.py "C:\Users\pnarb\Downloads\happyprinceother00wild3.pdf" -o ".\happy_prince_tr.docx" --ocr --no-ia-text
```

OCR tuning (optional):

```powershell
python .\book_translator.py "C:\Users\pnarb\Downloads\happyprinceother00wild3.pdf" -o ".\happy_prince_tr.docx" --ocr --ocr-profile auto
```

Profile options:

- `auto` (recommended): compares candidate OCR settings and picks the better one
- `clean`: cleaner scans, keeps more words
- `balanced`: default middle-ground
- `noisy`: stricter filtering for noisy scans

Translation backend options:

- `auto` (recommended): tries OPUS-MT first, falls back to Argos
- `opusmt`: Helsinki-NLP OPUS-MT local model (usually better quality)
- `argos`: current lightweight local model

OPUS-MT note: first run downloads model weights from Hugging Face. The app tries multiple OPUS model IDs automatically.

Manual override example:

```powershell
python .\book_translator.py "C:\Users\pnarb\Downloads\happyprinceother00wild3.pdf" -o ".\happy_prince_tr.docx" --ocr --ocr-profile noisy --ocr-min-conf 60
```

Quick test with first 5 pages only:

```powershell
python .\book_translator.py "C:\Users\pnarb\Downloads\happyprinceother00wild3.pdf" -o ".\happy_prince_tr_5pages.docx" --ocr --ocr-profile auto --max-pages 5
```

Test a specific page range (example: pages 11-40):

```powershell
python .\book_translator.py "C:\Users\pnarb\Downloads\happyprinceother00wild3.pdf" -o ".\happy_prince_tr_p11_40.docx" --ocr --ocr-profile auto --start-page 11 --max-pages 30
```

Force OPUS-MT backend:

```powershell
python .\book_translator.py "C:\Users\pnarb\Downloads\happyprinceother00wild3.pdf" -o ".\happy_prince_tr_opus.docx" --ocr --translator opusmt
```

If auto-detection fails, pass manual paths:

```powershell
python .\book_translator.py "C:\Users\pnarb\Downloads\happyprinceother00wild3.pdf" -o ".\happy_prince_tr.docx" --ocr --tesseract-cmd "C:\Program Files\Tesseract-OCR\tesseract.exe" --poppler-path "C:\Program Files\poppler\Library\bin"
```

Disable quality agents if needed:

```powershell
python .\book_translator.py "C:\Users\pnarb\Downloads\happyprinceother00wild3.pdf" -o ".\happy_prince_tr.docx" --ocr --no-agents
```

Disable second-pass style polish if needed:

```powershell
python .\book_translator.py "C:\Users\pnarb\Downloads\happyprinceother00wild3.pdf" -o ".\happy_prince_tr.docx" --ocr --no-style-polish
```

Control polish strength/context (for stronger novel flow):

```powershell
python .\book_translator.py "C:\Users\pnarb\Downloads\happyprinceother00wild3.pdf" -o ".\happy_prince_tr.docx" --ocr --polish-strength strong --polish-context-window 1
```

Source-linked page batch polish (default on for PDF):

```powershell
python .\book_translator.py "C:\Users\pnarb\Downloads\happyprinceother00wild3.pdf" -o ".\happy_prince_tr.docx" --ocr --polish-strength strong --polish-context-window 1 --polish-segment-size 4
```

Polish profiles:

- `fast`: lowest resource usage
- `balanced` (default): good quality/speed balance
- `quality`: stronger local rewrite profile (tries larger model first)

Hardware-aware auto-tuning:

- If selected profile is too heavy for available RAM/VRAM, it is auto-downgraded safely.
- Disable this behavior with `--no-polish-hw-auto`.

Example:

```powershell
python .\book_translator.py "C:\Users\pnarb\Downloads\happyprinceother00wild3.pdf" -o ".\happy_prince_tr.docx" --ocr --polish-profile quality
```

## Use (Web Upload UI)

```powershell
python .\app.py
```

Then open the local URL printed by Gradio.

The UI now supports two input modes:

- `Upload PDF/DOCX`
  - If PDF is uploaded and OCR quality on first pages looks weak, app auto-falls back to Internet Archive English source.
  - If OCR looks good, uploaded PDF continues normally.
- `Book name + author`
  - App searches Internet Archive text items, fetches English source, stores it locally, then translates.

Workflow in UI:

1. Select mode and provide inputs.
2. Click `Prepare source + Preview` to inspect extracted/fetched English text.
3. Click `Translate` to export Turkish `.docx`.

Additional UI options remain available (OCR settings, page range, backend, quality agents, style-polish profile).

### Multi-user LLM API usage

- In the web UI, each user can enter their own OpenAI key in `OpenAI API key (per user, used when backend=gpt)`.
- This key is applied per request and is not required to be shared globally.
- If the field is empty, app falls back to `OPENAI_API_KEY` environment variable.

CLI also supports a per-run key:

```powershell
python .\book_translator.py "C:\path\book.pdf" -o ".\book_tr.docx" --translator gpt --openai-model gpt-5.1 --openai-api-key "sk-..."
```

## Smoke Test

Run a quick no-translation smoke test:

```powershell
python .\scripts\smoke_test.py
```

Expected output: `Smoke test passed.`

## Notes

- Legal use notice:
  - Use this tool only with content you have legal rights to process (public-domain, copyright-expired, licensed, or your own content).
  - Do not use it to reproduce or distribute copyrighted works without permission from rights holders.
  - The authors/maintainers provide this software as-is and do not accept responsibility for misuse.

- For scanned image-only PDFs, enable OCR in UI or use `--ocr` in CLI.
- Translation quality depends on the open model; for novels, expect to do final human editing.
