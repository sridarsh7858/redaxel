---
title: Redaxel
emoji: 🔒
colorFrom: purple
colorTo: indigo
sdk: streamlit
sdk_version: 1.43.2
app_file: apps.py
pinned: false
---

# Redaxel — Intelligent Data Redaction & Annotation

A Streamlit app that finds personally identifiable information in documents and
removes it. Detection runs on [Microsoft Presidio](https://microsoft.github.io/presidio/)
with a spaCy NER model; the redaction itself is applied natively per format, so
PDFs and Word files come back with their original layout intact.

[![Redaxel demo](assets/demo.gif)](https://github.com/sridarsh7858/redaxel/releases/download/v1.0/demo.mp4)

*Click the demo above for the full-quality MP4 (1280×800), also in [`assets/demo.mp4`](assets/demo.mp4).*

<!--  TO EMBED THE MP4 AS A REAL VIDEO PLAYER  -------------------------------
  GitHub strips <video> tags from README markdown, and a bare .mp4 URL renders
  as a plain link, so a repo-hosted MP4 cannot play inline. The one exception
  is GitHub's own attachment URLs, which only its web uploader can mint:

    1. Open https://github.com/sridarsh7858/redaxel/issues/new
    2. Drag assets/demo.mp4 into the comment box and wait for the upload
    3. It inserts  https://github.com/user-attachments/assets/<uuid>
    4. Copy that URL, close the issue without submitting
    5. Replace the image line above with that URL on a line by itself

  GitHub renders those URLs as an inline <video> player automatically.
---------------------------------------------------------------------------- -->

## What it does

Three processing modes, each applied natively to the format you give it:

| Mode | Plain text | PDF | DOCX |
|---|---|---|---|
| **redact** | `■■■■■` blocks | text removed from the content stream | `■■■■■` blocks |
| **replace** | `<PERSON>` | `<Person>` overlay on white fill | `<Person>`, resized |
| **highlight** | inline annotated preview | yellow highlight annotations | yellow run highlighting |

PDF redaction uses PyMuPDF's `apply_redactions()`, so the underlying text is
genuinely removed from the file rather than covered with a black rectangle.

Detected entity types: `PERSON`, `EMAIL_ADDRESS`, `PHONE_NUMBER`, `LOCATION`,
`DATE_TIME`, `CREDIT_CARD`, `IBAN_CODE`, `CRYPTO`, `IP_ADDRESS`, `URL`, `NRP`,
`FRENCH_SSN`, `FRENCH_PASS`.

## Setup

Requires Python 3.12.

```bash
python -m venv .venv
.venv\Scripts\activate          # Windows
# source .venv/bin/activate     # macOS / Linux

pip install -r requirements.txt
python -m spacy download en_core_web_lg
```

`en_core_web_lg` is a ~600 MB download and is what the app loads by default.

## Running

```bash
python -m streamlit run apps.py
```

Then open <http://localhost:8501>.

Run it from this directory — `recognizers.yaml` and `en_demo_text.txt` are
loaded by relative path.

> **Use `python -m streamlit`, not a bare `streamlit run`.** If you have another
> Python distribution on your PATH (Anaconda is the usual culprit), a bare
> `streamlit` resolves to *its* interpreter, which won't have this project's
> dependencies, and the app dies at `import fitz`.

### A note on the torch warning

`.streamlit/config.toml` sets `fileWatcherType = "none"`. Streamlit's source
watcher reads `module.__path__._path` on every loaded module; spaCy pulls in
thinc, thinc imports torch, and `torch._classes.__getattr__` turns that lookup
into `RuntimeError: Tried to instantiate class '__path__._path'`. Streamlit
catches it, so it is only log noise — but it repeats on every rerun. Disabling
the watcher avoids it, at the cost of auto-rerun on file save (use **Rerun** in
the browser instead).

## Project layout

```
apps.py                       Streamlit UI + per-format processing
presidio_helpers.py           Analyzer/anonymizer engine wiring, cached
presidio_nlp_engine_config.py NLP engine + recognizer registry setup
transformers_class.py         Optional HuggingFace NER recognizer (unused by default)
recognizers.yaml              Custom regex recognizers (FRENCH_SSN, FRENCH_PASS)
```

## Known limitations

- **DOCX matching is per-run.** If Word splits an entity across runs (because
  half of it is bold, or from edit history), that entity won't be matched. The
  PDF and plain-text paths don't have this problem.
- Presidio returns overlapping detections (a `URL` inside an `EMAIL_ADDRESS`, an
  `IP_ADDRESS` inside a `DATE_TIME`). These are collapsed for display, and
  redaction covers the union.
- Detection is statistical. **Always review output before treating a document as
  safe to share.**

## Credits

Derived from [AliaeAI/Anonymizer_demo](https://huggingface.co/spaces/AliaeAI/Anonymizer_demo)
on HuggingFace Spaces, which builds on Microsoft's Presidio Streamlit demo.
