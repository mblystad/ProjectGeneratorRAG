# Mini-RAG: General Project Pipeline (Local Ollama)
Developed with AI. This is meant to be as-simple-as-possible RAG demonstration. 
Local-first, two-file pipeline + GUI that turns your own materials into **up to five project ideas based on your materials** with **scores, rationales, and citations**, plus **PDF/DOCX export**. Runs locally with **Ollama** after downloading dependencies and a model.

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
* `app_gui.py` — **CustomTkinter** GUI with model picker, creativity/advanced options, progress bar, and export buttons.

> User settings persist in `.mini_rag_gui_settings.json` (auto-created).

---

## Quickstart (GUI)

Use Python 3.10 or newer with Tk and a graphical desktop. On Debian/Ubuntu, install your Python version's Tk support (typically `python3-tk`) if `python -m tkinter` does not open a window.

```bash
git clone https://github.com/mblystad/ProjectGeneratorRAG.git
cd ProjectGeneratorRAG
python -m venv .venv
```

Activate the environment: `source .venv/bin/activate` on macOS/Linux, or `.\.venv\Scripts\Activate.ps1` in Windows PowerShell. If your Python command is `python3`, use it to create the environment.

Install [Ollama](https://ollama.com/download). Start the Ollama desktop app or run `ollama serve` in a **separate** terminal if it is not already running. Then, in the project terminal:

```bash
python -m pip install -r requirements.txt
ollama pull llama3.1:8b
python app_gui.py
```

**Use it:**

1. **Browse** → pick a folder with **PDF/TXT/MD**. Try the included `examples/materials` folder for a first run.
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
    materials_folder="./examples/materials",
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
* **PDF extraction:** tries **pypdf**; can fall back to **PyMuPDF** if installed
* **Chunking:** ~1800 chars with 200-char overlap
* **Ranking:** simple token-overlap scoring (Theme + Description → top-K packs)
* **Citations:** normalize to internal pack IDs and **auto-fill** if missing
* **Validation:** flags summary sentences with low lexical support in selected packs

---

## Models & Config

* Default model: `llama3.1:8b` (works on CPU; faster with CUDA).
* Context: set via `gen={"num_ctx": 4096}` (increase if your model supports it).
* Forwarded options: `top_p`, `top_k`, `repeat_penalty`, `mirostat`, `mirostat_tau`, `mirostat_eta`.

The default endpoint is local. To connect to a different server, set its address before starting the app or pass `base_url` to `OllamaClient`. The selected document excerpts are sent to that server:

```bash
# mac/linux
export OLLAMA_HOST=127.0.0.1:11435

# PowerShell
$env:OLLAMA_HOST = "127.0.0.1:11435"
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

* Run `ollama list` and enter an installed tag in the GUI. For a smaller model, try `ollama pull llama3.2:3b` and select that tag.

**PDF text extraction empty**

* Some PDFs are image-only or oddly encoded. For PDFs that contain text but fail in pypdf, optionally install the fallback with `python -m pip install pymupdf`.
* OCR scanned PDFs to text first and rerun.

**Slow generation**

* Try a smaller model or enable CUDA.
* Reduce `max_packs` or increase chunk size to lower pack count.

---

## Project Structure

```
.
├── general_project_pipeline.py     # pipeline + exporters
├── app_gui.py                 # GUI (CustomTkinter)
├── examples/materials/             # synthetic first-run input
├── requirements.txt                # runtime Python dependencies
└── tests/test_smoke.py             # model-free smoke tests
```

---

## Requirements

Install the Python packages from `requirements.txt`. Ollama and its model are separate installs.

Run the smoke tests from the project directory with `python -m unittest discover -s tests -v`. They exercise document loading, the generation and judging pipeline with simulated Ollama responses, and both exports. They do not require a model or test model output quality.

---

## License

No license is currently specified.
