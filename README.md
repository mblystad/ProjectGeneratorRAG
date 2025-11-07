# Mini-RAG: General Project Pipeline (Local Ollama)
Developed with AI. This is meant to be as-simple-as-possible RAG demonstration. 
Local-first, two-file pipeline + GUI that turns your own materials into **5 grounded project ideas** with **scores, rationales, and citations**, plus **PDF/DOCX export**. Works fully offline with **Ollama** (CPU or CUDA).

* Ingests **PDF / TXT / MD**
* Chunks → ranks → generates ideas (JSON) → judges (4-criteria) → validates grounding
* Auto-fixes/normalizes citations to source packs
* Exports **PDF** and **DOCX**
* GUI shows progress + logs + timings

In other words: put your files/background stuff in a folder (currently supports txt, pdf, md). Then ask the question: what kind of ideas do you want?
---

## Table of Contents

* [What’s Included](#whats-included)
* [Quickstart (GUI)](#quickstart-gui)
* [Quickstart (Programmatic)](#quickstart-programmatic)
* [Inputs & Processing](#inputs--processing)
* [Models & Config](#models--config)
* [Exports](#exports)
* [Performance Notes](#performance-notes)
* [Troubleshooting](#troubleshooting)
* [Project Structure](#project-structure)
* [Requirements](#requirements)
* [License](#license)

---

## What’s Included

* `general_project_pipeline.py` — loaders, chunker, ranker, idea generator, judge, grounding validator, **PDF/DOCX exporters**.
* `mini_rag_app.py` — **CustomTkinter** GUI with model picker, creativity/advanced options, progress bar, and export buttons.

> User settings persist in `.mini_rag_gui_settings.json` (auto-created).

---

## Quickstart (GUI)

```bash
# 1) Install dependencies
pip install requests python-docx PyPDF2 pymupdf reportlab customtkinter

# 2) Start Ollama & pull a model
ollama serve
ollama pull llama3.1:8b    # or llama3:8b on older Ollama

# 3) Run the app
python mini_rag_app.py
```

**Use it:**

1. **Browse** → pick a folder with **PDF/TXT/MD**.
2. Enter a **Theme** and one or more **Description** lines.
3. Optionally tweak creativity/advanced sampling.
4. **Run** → then **Export Ideas PDF/DOCX**.

---

## Quickstart (Programmatic)

```python
from general_project_pipeline import OllamaClient, run_pipeline, export_ideas_docx

client = OllamaClient(model="llama3.1:8b")
res = run_pipeline(
    llm=client,
    materials_folder="./my_papers",
    program_theme="Reducing attrition in online psychology courses",
    descriptions=[
        "Low admin overhead",
        "Measurable within one semester",
        "Ground ideas in provided PDFs",
    ],
    gen={"temperature": 0.3, "top_p": 0.95, "top_k": 40, "repeat_penalty": 1.1},
)

ideas = res["ideas"]
export_ideas_docx(ideas, "ideas.docx", title=res["program_theme"], packs=res["packs"])
```

---

## Inputs & Processing

* **Files:** `.pdf`, `.txt`, `.md`
* **PDF extraction:** tries **PyPDF2**; falls back to **PyMuPDF (fitz)** if needed
* **Chunking:** ~1800 chars with 200-char overlap
* **Ranking:** simple token-overlap scoring (Theme + Description → top-K packs)
* **Citations:** normalize to internal pack IDs and **auto-fill** if missing
* **Validation:** flags summary sentences with low lexical support in selected packs

---

## Models & Config

* Default model: `llama3.1:8b` (works on CPU; faster with CUDA).
* Context: set via `gen={"num_ctx": 4096}` (increase if your model supports it).
* Forwarded options: `top_p`, `top_k`, `repeat_penalty`, `mirostat`, `mirostat_tau`, `mirostat_eta`.

Change Ollama host/port via env:

```bash
# mac/linux
export OLLAMA_HOST=127.0.0.1:11434

# PowerShell
$env:OLLAMA_HOST = "127.0.0.1:11434"
```

---

## Exports

* **PDF** (ReportLab): title page, score table, per-idea sections (scores, rationales, actions, meta, summary), sources, appendix.
* **DOCX** (python-docx): same content in Word format.

---

## Performance Notes

The GUI logs stages immediately (e.g., “Pipeline started”, “Loading documents…”).
Actual time depends on:

* File count/size (PDF parsing varies)
* Disk/CPU/GPU performance
* Model size/quantization
* Sampling settings

The app logs **timings per stage** so you can spot bottlenecks.

---

## Troubleshooting

**Ollama 404 / connection refused**

* Ensure `ollama serve` is running and host/port match `OLLAMA_HOST`.

**Model tag not found**

* Use `ollama pull llama3:8b` on older servers, or update Ollama.
* Sanity check with `ollama pull tinyllama`.

**PDF text extraction empty**

* Some PDFs are image-only or oddly encoded. We try PyPDF2 first, then PyMuPDF.
* If both fail, OCR the PDF to text first and rerun.

**Slow generation**

* Try a smaller model or enable CUDA.
* Reduce `max_packs` or increase chunk size to lower pack count.

---

## Project Structure

```
.
├── general_project_pipeline.py     # pipeline + exporters
├── mini_rag_app.py                 # GUI (CustomTkinter)
├── .mini_rag_gui_settings.json     # auto-created (optional)
└── requirements.txt                # optional pinning
```

---

## Requirements

```text
requests
python-docx
PyPDF2
pymupdf
reportlab
customtkinter
```

---

## License

None. Use at your own risk. Contributions welcome.
