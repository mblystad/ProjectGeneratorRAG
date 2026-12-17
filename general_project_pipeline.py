# general_project_pipeline.py
from __future__ import annotations
import os, re, json, math, time, requests, html
from typing import List, Dict, Any, Optional, Callable
from dataclasses import dataclass, asdict
from pathlib import Path
from collections import Counter

# ---- DOCX (python-docx)
from docx import Document
from docx.shared import Pt
from docx.enum.text import WD_ALIGN_PARAGRAPH
from docx.oxml import OxmlElement
from docx.oxml.ns import qn

# ======================================================
# ===============   OLLAMA CLIENT   ====================
# ======================================================

class OllamaClient:
    def __init__(self, model="llama3.1:8b", base_url=None):
        self.model = model
        if base_url is None:
            base_url = os.environ.get("OLLAMA_HOST", "").strip() or "http://localhost:11434"
        base_url = base_url.strip()
        if "://" not in base_url:
            base_url = f"http://{base_url}"
        self.base_url = base_url.rstrip("/")

    def generate(
        self,
        prompt: str,
        temperature: float = 0.2,
        num_ctx: int = 4096,
        fmt: Optional[str] = None,
        timeout: int = 180,
        options: Optional[dict] = None,
    ) -> str:
        ollama_opts = {"temperature": temperature, "num_ctx": num_ctx}
        if isinstance(options, dict):
            ollama_opts.update(options)

        payload = {"model": self.model, "prompt": prompt, "options": ollama_opts, "stream": False}
        if fmt:
            payload["format"] = fmt

        r = requests.post(f"{self.base_url}/api/generate", json=payload, timeout=timeout)
        r.raise_for_status()
        data = r.json()
        if isinstance(data, dict) and "response" in data:
            return data["response"]
        return json.dumps(data)

# ======================================================
# ===============        TYPES        ==================
# ======================================================

@dataclass
class DocUnit:
    source_id: str
    display_name: str
    text: str
    meta: Dict[str, Any]

@dataclass
class ContextPack:
    pack_id: str
    source_id: str
    header: str
    text: str
    score: float = 0.0

# ======================================================
# ===============       HELPERS       ==================
# ======================================================

_WORD_RE = re.compile(r"[A-Za-zÅÄÖÆØåäöæø0-9\-']+")

def _strip_noise(s: str, max_len=600) -> str:
    s = re.sub(r"```.*?```", " ", s, flags=re.S)
    s = re.sub(r"\bhttps?://\S+\b", "", s)
    s = re.sub(r"\s+", " ", s).strip()
    return s[:max_len].rstrip(" .,") if max_len else s

def _normalize_tokens(s: str) -> List[str]:
    return [w.lower() for w in _WORD_RE.findall(s or "")]

def normalize_packs_cited(p):
    if not isinstance(p, list): return []
    return [str(x) for x in p if isinstance(x, str) and len(x) > 2][:5]

META_BAD = ["list of papers", "summarize", "overview", "review", "compile", "bibliography"]
def meta_bad(title, summary):
    txt = (title + " " + summary).lower()
    return any(w in txt for w in META_BAD)

def sanitize_idea(i: Dict[str, Any]) -> Dict[str, Any]:
    import re as _re
    out = dict(i)
    out["title"] = _strip_noise(out.get("title", ""), 120) or "Untitled"
    out["summary"] = _strip_noise(out.get("summary", ""), 900)
    acts = out.get("actions")
    if isinstance(acts, str):
        acts = [a.strip(" •-\t") for a in _re.split(r"[\n;•\-]+", acts) if a.strip()]
    elif isinstance(acts, list):
        acts = [str(a) for a in acts]
    else:
        acts = []
    out["actions"] = [_strip_noise(a, 160) for a in acts if len(a.strip()) > 0][:6]
    for f in ["success_metric", "cost_band", "time_band"]:
        if isinstance(out.get(f), str): out[f] = _strip_noise(out[f], 80)
        else: out[f] = ""
    out["packs_cited"] = normalize_packs_cited(out.get("packs_cited", []))
    return out

def is_actionable(idea: Dict[str, Any]) -> bool:
    return len([a for a in idea.get("actions", []) if len(a) > 3]) >= 2

# ======================================================
# ========  PDF TEXT EXTRACTION (pypdf -> PyMuPDF)  ======
# ======================================================

def _read_pdf_text(path: Path) -> str:
    # 1) Try pypdf
    try:
        from pypdf import PdfReader
        txt = []
        with open(path, "rb") as f:
            reader = PdfReader(f)
            for page in reader.pages:
                try:
                    t = page.extract_text() or ""
                    if t: txt.append(t)
                except Exception:
                    continue
        t = "\n".join(txt)
        if t.strip():
            return t
    except Exception:
        pass
    # 2) Fallback to PyMuPDF (fitz)
    try:
        import fitz  # PyMuPDF
        with fitz.open(str(path)) as doc:
            parts = [page.get_text() for page in doc]
        return "\n".join(t for t in parts if t)
    except Exception:
        return ""

# ======================================================
# ========    SOURCE LOADING & CHUNKING     ============
# ======================================================

ALLOWED_EXTS = {".txt", ".md", ".pdf"}

def load_documents(folder: str) -> List[DocUnit]:
    docs = []
    root = Path(folder)
    for f in root.rglob("*"):
        if f.suffix.lower() not in ALLOWED_EXTS:
            continue
        try:
            if f.suffix.lower() in {".txt", ".md"}:
                text = f.read_text(encoding="utf-8", errors="ignore")
            elif f.suffix.lower() == ".pdf":
                text = _read_pdf_text(f)
            else:
                text = ""
            text = text or ""
            if text.strip():
                docs.append(DocUnit(f"{f.name}#unit=1", f.name, text, {}))
        except Exception:
            continue
    return docs

def _chunk_text(text: str, chunk_size: int = 1800, overlap: int = 200) -> List[str]:
    text = re.sub(r"\s+", " ", text or "").strip()
    if not text:
        return []
    chunks = []
    i = 0
    n = len(text)
    while i < n:
        j = min(n, i + chunk_size)
        chunks.append(text[i:j])
        if j == n:
            break
        i = max(j - overlap, i + 1)
    return chunks

def make_packs(docs: List[DocUnit], max_packs: int = 80) -> List[ContextPack]:
    packs: List[ContextPack] = []
    for d in docs:
        for idx, ch in enumerate(_chunk_text(d.text), start=1):
            if not ch.strip():
                continue
            head = f"[{d.source_id}] {d.display_name} (chunk {idx})"
            packs.append(ContextPack(f"{d.source_id}::{idx}", d.source_id, head, _strip_noise(ch, 2000)))
            if len(packs) >= max_packs:
                break
        if len(packs) >= max_packs:
            break
    return packs

# ======================================================
# ===============   RELEVANCE SCORING   ================
# ======================================================

def _score_packs(packs: List[ContextPack], query_text: str) -> List[ContextPack]:
    q_tokens = _normalize_tokens(query_text)
    if not q_tokens:
        return packs
    q_counts = Counter(q_tokens)
    for p in packs:
        toks = _normalize_tokens(p.text)
        c = Counter(toks)
        score = sum(c.get(t, 0) * w for t, w in q_counts.items())
        norm = max(1.0, math.log10(len(toks) + 10))
        p.score = score / norm
    packs.sort(key=lambda x: x.score, reverse=True)
    return packs

def _top_relevant_packs_for_text(text: str, packs: List[ContextPack], k: int = 3) -> List[ContextPack]:
    tmp = [ContextPack(p.pack_id, p.source_id, p.header, p.text, 0.0) for p in packs]
    _score_packs(tmp, text)
    return tmp[:k]

# ======================================================
# ===============     PROMPT BUILDERS    ===============
# ======================================================

def build_ideas_prompt(theme, descriptions, packs, blue_sky=False):
    ctx = "\n".join([f"\n==== PACK {p.pack_id}\n{p.text[:800]}" for p in packs])
    desc = "\n".join("- " + d for d in descriptions)
    creativity = "Be imaginative but grounded." if blue_sky else "Be practical and feasible."
    return f"""
{creativity}

Theme: {theme}

User descriptions / needs:
{desc}

Based on the PACKS, propose EXACTLY 5 actionable research ideas, not reviews.
Return STRICT JSON ONLY (no extra text):
{{
  "ideas": [
    {{
      "title": "",
      "summary": "",
      "actions": [""],
      "success_metric": "",
      "cost_band": "",
      "time_band": "",
      "packs_cited": ["PACK_ID_1","PACK_ID_2"]
    }},
    ...
  ]
}}
Each idea must be feasible within weeks, with realistic cost and a measurable outcome.
For "packs_cited" use up to 3 PACK IDs from the list below (exact string), not keywords.

PACKS:
{ctx}
"""

def build_judge_prompt(idea: Dict[str, Any], packs: List[ContextPack], strict: bool = False) -> str:
    ctx = "\n".join([p.text[:600] for p in packs])
    acts = "\n".join(f"- {a}" for a in idea.get("actions", []))
    guidance = """
Scoring guidance (be conservative):
- 3.0 = typical/expected; 4.0 = clearly above average; 5.0 = exceptional with strong justification.
- Avoid giving 5 unless truly outstanding and well-supported by PACKS.
- Penalize vagueness, over-claiming, or lack of grounding.
- At least one criterion should be <5 in most realistic cases.
""" if strict else ""
    return f"""
Judge this idea on a 1–5 scale for each criterion, short JSON only:
{{"novelty":{{"score":1,"rationale":""}},
 "feasibility":{{"score":1,"rationale":""}},
 "economic_load":{{"score":1,"rationale":""}},
 "time_to_execute":{{"score":1,"rationale":""}}}}
{guidance}
Idea: {idea.get('title')}
Summary: {idea.get('summary')}
Actions:
{acts}
PACKS: {ctx}
"""

# ======================================================
# ============   ROBUST JSON EXTRACTION   ==============
# ======================================================

def extract_json(text: str) -> Dict[str, Any]:
    try:
        return json.loads(text)
    except Exception:
        pass
    try:
        m = re.search(r"\{[^{}]*\"ideas\"[^{}]*\}|\{.*\"ideas\".*\}", text, flags=re.S)
        if m:
            return json.loads(m.group(0))
    except Exception:
        pass
    try:
        start = text.find("{"); end = text.rfind("}")
        if start != -1 and end != -1 and end > start:
            return json.loads(text[start:end+1])
    except Exception:
        pass
    return {}

# ======================================================
# ==============   GROUNDING VALIDATOR   ===============
# ======================================================

_SENT_SPLIT = re.compile(r"(?<=[.!?])\s+")

def _split_sentences(text: str) -> List[str]:
    text = (text or "").strip()
    if not text:
        return []
    sents = []
    for s in _SENT_SPLIT.split(text):
        s = s.strip()
        if s:
            sents.append(s)
    return sents

def _supported_by_packs(sentence: str, packs: List[ContextPack], overlap_thr: float = 0.35) -> bool:
    s = sentence.strip()
    if not s or len(s) < 12:
        return True
    for p in packs:
        if s.lower() in p.text.lower():
            return True
    stoks = set(_normalize_tokens(s))
    if not stoks:
        return True
    for p in packs:
        ptoks = set(_normalize_tokens(p.text))
        inter = stoks & ptoks
        if len(stoks) > 0 and (len(inter) / len(stoks)) >= overlap_thr:
            return True
    return False

def validate_grounding(idea: Dict[str, Any], packs: List[ContextPack]) -> Dict[str, Any]:
    summary = idea.get("summary", "") or ""
    unsupported = []
    for sent in _split_sentences(summary):
        if not _supported_by_packs(sent, packs):
            unsupported.append({"sentence": sent})
        if len(unsupported) >= 8:
            break
    return {"unsupported_sentences": unsupported}

# ======================================================
# ==============   CITATION REMAPPING   ================
# ======================================================

def _build_pack_indices(packs: List[ContextPack]):
    by_id = {p.pack_id: p for p in packs}
    by_name = {p.header.lower(): p for p in packs}
    return by_id, by_name

def _remap_citations(idea: Dict[str, Any], packs: List[ContextPack]) -> None:
    raw = normalize_packs_cited(idea.get("packs_cited", []))
    by_id, by_name = _build_pack_indices(packs)
    norm_ids = []
    for s in raw:
        s_l = s.strip()
        if s_l in by_id:
            norm_ids.append(s_l); continue
        s_low = s_l.lower()
        for key, p in by_name.items():
            if s_low in key:
                norm_ids.append(p.pack_id); break
    seen, out_ids = set(), []
    for pid in norm_ids:
        if pid in by_id and pid not in seen:
            seen.add(pid); out_ids.append(pid)
        if len(out_ids) >= 5: break
    out_names = [by_id[pid].header for pid in out_ids]
    idea["packs_cited_ids"] = out_ids
    idea["packs_cited"] = out_names

def _ensure_citations_present(idea: Dict[str, Any], packs: List[ContextPack]) -> None:
    if idea.get("packs_cited") or idea.get("packs_cited_ids"):
        return
    basis = " ".join([idea.get("title",""), idea.get("summary","")] + idea.get("actions", []))
    top = _top_relevant_packs_for_text(basis, packs, k=3)
    idea["packs_cited_ids"] = [p.pack_id for p in top]
    idea["packs_cited"] = [p.header for p in top]

# ======================================================
# ===============      CORE LOGIC       ================
# ======================================================

def _ollama_options_from_gen(gen: Optional[dict]) -> dict:
    if not isinstance(gen, dict):
        return {}
    opts = {}
    for k in ["top_p", "top_k", "repeat_penalty", "mirostat", "mirostat_tau", "mirostat_eta"]:
        if k in gen:
            opts[k] = gen[k]
    return opts

def generate_ideas(llm: OllamaClient, theme, descriptions, packs, gen: Optional[dict] = None, blue_sky: bool = False):
    temperature = (gen or {}).get("temperature", 0.2)
    num_ctx = (gen or {}).get("num_ctx", 4096)
    extra_opts = _ollama_options_from_gen(gen)

    def _try(fmt_flag):
        raw = llm.generate(
            build_ideas_prompt(theme, descriptions, packs, blue_sky=blue_sky),
            temperature=temperature, num_ctx=num_ctx, fmt=fmt_flag, options=extra_opts
        )
        data = extract_json(raw)
        return data.get("ideas", []), raw

    ideas, _ = _try("json")
    if not ideas:
        ideas, _ = _try(None)

    cleaned = [sanitize_idea(i) for i in ideas if not meta_bad(i.get("title",""), i.get("summary",""))]
    cleaned = [i for i in cleaned if is_actionable(i)]
    if not cleaned and ideas:
        cleaned = [sanitize_idea(i) for i in ideas][:5]

    seen, uniq = set(), []
    for i in cleaned:
        t = i.get("title","").strip().lower()
        if t and t not in seen:
            seen.add(t); uniq.append(i)

    for i in uniq:
        _remap_citations(i, packs)
        _ensure_citations_present(i, packs)

    return uniq[:5]

def judge_idea(llm: OllamaClient, idea, packs, gen: Optional[dict] = None):
    temperature = (gen or {}).get("temperature", 0.2)
    num_ctx = (gen or {}).get("num_ctx", 4096)
    extra_opts = _ollama_options_from_gen(gen)

    def _do(strict: bool):
        raw = llm.generate(
            build_judge_prompt(idea, packs, strict=strict),
            temperature=temperature, num_ctx=num_ctx, fmt="json", options=extra_opts
        )
        j = extract_json(raw)
        def val(x):
            try: return float(x)
            except: return 3.0
        scores = {k: val((v or {}).get("score")) for k, v in j.items() if isinstance(v, dict)}
        avg = round(sum(scores.values())/4, 2) if scores else 3.0
        return {"avg": avg, **j}, scores

    result, scores = _do(strict=False)
    vals = list(scores.values())
    if vals and (all(v >= 4.75 for v in vals) or (max(vals) - min(vals) <= 0.25)):
        result, _ = _do(strict=True)
    return result

def run_pipeline(
    llm: Optional[OllamaClient] = None,
    materials_folder: str = "",
    program_theme: Optional[str] = None,
    descriptions: Optional[List[str]] = None,
    template_text: Optional[str] = None,
    progress_cb: Optional[Callable[[str, int], None]] = None,
    gen: Optional[dict] = None,
    blue_sky: bool = False,
    theme: Optional[str] = None,
    **_ignored
) -> Dict[str, Any]:

    the_theme = program_theme or theme or "General project generation"
    llm = llm or OllamaClient()
    descriptions = descriptions or ["Create a useful plan strictly from the provided materials."]

    # Loading
    t0 = time.perf_counter()
    if progress_cb: progress_cb("Loading documents…", 5)
    docs = load_documents(materials_folder)
    if not docs:
        raise ValueError(
            "No readable .txt, .md, or .pdf sources found. "
            "Choose a folder with text files or text-based PDFs; scanned PDFs need OCR first."
        )
    t1 = time.perf_counter()
    total_chars = sum(len(d.text) for d in docs)
    if progress_cb:
        progress_cb(f"Loaded {len(docs)} documents in {t1 - t0:.2f}s (text size: {total_chars} chars)", 12)

    # Chunking
    t2 = time.perf_counter()
    if progress_cb: progress_cb("Chunking & building packs…", 15)
    packs = make_packs(docs, max_packs=80)
    t3 = time.perf_counter()
    if progress_cb:
        progress_cb(f"Built {len(packs)} packs in {t3 - t2:.2f}s", 22)

    # Ranking
    t4 = time.perf_counter()
    if progress_cb: progress_cb("Ranking context…", 25)
    query_text = the_theme + " | " + " ".join(descriptions)
    _score_packs(packs, query_text)
    t5 = time.perf_counter()
    if progress_cb:
        progress_cb(f"Ranked packs in {t5 - t4:.2f}s", 30)

    top_for_ideas = packs[:20]
    top_for_judge = packs[:8]

    # Idea generation (heavy)
    t6 = time.perf_counter()
    if progress_cb: progress_cb("Generating ideas…", 40)
    ideas = generate_ideas(llm, the_theme, descriptions, top_for_ideas, gen=gen, blue_sky=blue_sky)
    t7 = time.perf_counter()
    if progress_cb:
        progress_cb(f"Generated {len(ideas)} ideas in {t7 - t6:.2f}s", 55)

    # Judging
    if progress_cb: progress_cb("Judging ideas…", 60)
    for i, idea in enumerate(ideas, start=1):
        if progress_cb:
            pct = 60 + int(20 * (i - 1) / max(1, len(ideas)))
            progress_cb(f"Judging idea {i}/{len(ideas)}…", pct)
        idea["judge"] = judge_idea(llm, idea, top_for_judge, gen=gen)
    if progress_cb: progress_cb("Judging complete.", 80)

    # Grounding validation
    if progress_cb: progress_cb("Validating grounding…", 82)
    for i, idea in enumerate(ideas, start=1):
        idea["validation"] = validate_grounding(idea, top_for_judge)
    if progress_cb: progress_cb("Validation complete.", 90)

    # Ranking
    if progress_cb: progress_cb("Ranking…", 92)
    ideas = sorted(ideas, key=lambda x: -x["judge"].get("avg", 0))
    for idx, i in enumerate(ideas, 1):
        i["rank"] = idx

    # Package
    if progress_cb: progress_cb("Packaging results", 98)
    result = {
        "program_theme": the_theme,
        "theme": the_theme,
        "ideas": ideas,
        "packs": [asdict(p) for p in packs]
    }
    if progress_cb: progress_cb("Done", 100)
    return result

# ======================================================
# ==============      EXPORT: DOCX       ===============
# ======================================================

def export_ideas_docx(ideas, out_path, title="Grounded Ideas", packs=None):
    def _set_cell_shading(cell, fill_hex="D9D9D9"):
        tc = cell._tc
        tcPr = tc.get_or_add_tcPr()
        shd = OxmlElement('w:shd')
        shd.set(qn('w:fill'), fill_hex)
        tcPr.append(shd)

    def _auto_fit(table):
        for row in table.rows:
            for cell in row.cells:
                if cell.paragraphs:
                    cell.paragraphs[0].paragraph_format.space_before = Pt(0)
                    cell.paragraphs[0].paragraph_format.space_after = Pt(2)

    def _p(doc, text="", size=10, bold=False, italic=False, space_before=2, space_after=2, align=None):
        p = doc.add_paragraph()
        r = p.add_run(text)
        r.font.size = Pt(size)
        r.bold = bold
        r.italic = italic
        if align is not None:
            p.alignment = align
        pf = p.paragraph_format
        pf.space_before = Pt(space_before)
        pf.space_after = Pt(space_after)
        return p

    def _fmt(x, nd=2):
        try: return f"{float(x):.{nd}f}"
        except: return str(x)

    doc = Document()
    t = doc.add_heading(title, level=0)
    t.alignment = WD_ALIGN_PARAGRAPH.CENTER
    _p(doc, "", space_after=2)

    header = ["#", "Idea", "Avg", "Novelty", "Feasibility", "Cost", "Time"]
    rows = []
    for i in ideas:
        j = i.get("judge", {}) or {}
        rows.append([
            str(i.get("rank","-")),
            str(i.get("title",""))[:120],
            _fmt(j.get("avg","-")),
            str((j.get("novelty") or {}).get("score","-")),
            str((j.get("feasibility") or {}).get("score","-")),
            str((j.get("economic_load") or {}).get("score","-")),
            str((j.get("time_to_execute") or {}).get("score","-")),
        ])

    tbl = doc.add_table(rows=1+len(rows), cols=len(header))
    try: tbl.style = "Light List Accent 1"
    except Exception: pass

    for c, text in enumerate(header):
        cell = tbl.cell(0, c)
        cell.text = text
        _set_cell_shading(cell, "EAEAEA")
        if cell.paragraphs:
            p = cell.paragraphs[0]
            p.alignment = WD_ALIGN_PARAGRAPH.CENTER
            if p.runs: p.runs[0].bold = True

    for r_i, row in enumerate(rows, start=1):
        for c_i, val in enumerate(row):
            cell = tbl.cell(r_i, c_i)
            cell.text = str(val)
            if c_i in (0, 2, 3, 4, 5, 6):
                for p in cell.paragraphs:
                    p.alignment = WD_ALIGN_PARAGRAPH.CENTER

    _p(doc, "", space_after=4)

    packs = packs or []
    by_id = {p.get("pack_id"): p for p in packs}

    def _pretty_pack(pdict):
        if not pdict: return ""
        header = pdict.get("header")
        if header:
            return header
        file = pdict.get("file","")
        chunk = pdict.get("chunk_index","?")
        path = pdict.get("path","")
        base = file or path or "(unknown source)"
        extra = f" — chunk {chunk}" if file else ""
        return f"{base}{extra}"

    for idx, idea in enumerate(ideas, start=1):
        doc.add_page_break()
        doc.add_heading(f"{idx}. {idea.get('title','Untitled')}", level=1)

        j = idea.get("judge", {}) or {}
        meta_line = f"Score avg: {_fmt(j.get('avg','-'))}"
        n = (j.get('novelty') or {}).get('score');  f = (j.get('feasibility') or {}).get('score')
        c = (j.get('economic_load') or {}).get('score');  tme = (j.get('time_to_execute') or {}).get('score')
        meta_line += f" | N:{n if n is not None else '-'}  F:{f if f is not None else '-'}  Cost:{c if c is not None else '-'}  Time:{tme if tme is not None else '-'}"
        _p(doc, meta_line, size=10)

        jt_header = ["Criterion", "Score", "Rationale"]
        jt_rows = [
            ["Novelty", str((j.get("novelty") or {}).get("score","-")), (j.get("novelty") or {}).get("rationale","")],
            ["Feasibility", str((j.get("feasibility") or {}).get("score","-")), (j.get("feasibility") or {}).get("rationale","")],
            ["Economic load", str((j.get("economic_load") or {}).get("score","-")), (j.get("economic_load") or {}).get("rationale","")],
            ["Time to execute", str((j.get("time_to_execute") or {}).get("score","-")), (j.get("time_to_execute") or {}).get("rationale","")],
        ]
        jt = doc.add_table(rows=1+len(jt_rows), cols=len(jt_header))
        for c_i, text in enumerate(jt_header):
            cell = jt.cell(0, c_i); cell.text = text
            shd = OxmlElement('w:shd'); shd.set(qn('w:fill'), "DDEBF7")
            jt.cell(0, c_i)._tc.get_or_add_tcPr().append(shd)
            if cell.paragraphs and cell.paragraphs[0].runs:
                cell.paragraphs[0].runs[0].bold = True
        for r_i, row in enumerate(jt_rows, start=1):
            for c_i, val in enumerate(row):
                cell = jt.cell(r_i, c_i); cell.text = str(val)
                if c_i == 1:
                    for p in cell.paragraphs: p.alignment = WD_ALIGN_PARAGRAPH.CENTER

        acts = [a for a in (idea.get("actions") or []) if isinstance(a, str) and a.strip()]
        if acts:
            _p(doc, "Actions", size=11, bold=True, space_before=6, space_after=2)
            for a in acts[:6]:
                para = doc.add_paragraph(a)
                try: para.style = doc.styles['List Bullet']
                except KeyError: pass

        sm = idea.get("success_metric","");  cb = idea.get("cost_band","");  tb = idea.get("time_band","")
        meta_bits = []
        if sm: meta_bits.append(f"Success metric: {sm}")
        if cb: meta_bits.append(f"Cost band: {cb}")
        if tb: meta_bits.append(f"Time band: {tb}")
        if meta_bits:
            _p(doc, " — ".join(meta_bits), size=9, italic=True, space_before=2, space_after=2)

        if idea.get("summary"):
            _p(doc, "Summary", size=11, bold=True, space_before=6, space_after=2)
            _p(doc, idea["summary"], size=10, space_after=2)

        val = idea.get("validation", {}) or {}
        unsupported = val.get("unsupported_sentences", []) or []
        samples = [u.get("sentence","") for u in unsupported if 5 < len(u.get("sentence","")) < 220][:3]
        if samples:
            _p(doc, "Unsupported sentences (sample)", size=10, bold=True, space_before=4, space_after=2)
            for s in samples:
                para = doc.add_paragraph(s)
                try: para.style = doc.styles['List Bullet']
                except KeyError: pass

        cited_ids = idea.get("packs_cited_ids", []) or []
        if cited_ids:
            _p(doc, "Exact sources (model-cited)", size=10, bold=True, space_before=6, space_after=2)
            for pid in cited_ids:
                p = by_id.get(pid)
                if p:
                    _p(doc, f"• {_pretty_pack(p)}", size=9, space_before=0, space_after=1)

        if not cited_ids and packs:
            _p(doc, "Relevant documents (computed)", size=10, bold=True, space_before=4, space_after=2)
            for p in packs[:3]:
                _p(doc, f"• {_pretty_pack(p)}", size=9, space_before=0, space_after=1)

    doc.save(out_path)

# ======================================================
# ==============      EXPORT: PDF        ===============
# ======================================================

def export_ideas_pdf(ideas, out_path, title="Grounded Ideas", packs=None):
    from reportlab.lib.pagesizes import A4
    from reportlab.platypus import SimpleDocTemplate, Paragraph, Spacer, Table, TableStyle, PageBreak, ListFlowable, ListItem
    from reportlab.lib.styles import getSampleStyleSheet, ParagraphStyle
    from reportlab.lib import colors

    def _clean_for_pdf(s: str) -> str:
        s = html.escape(s or "", quote=True)
        return s.replace("{","").replace("}","").replace("[","").replace("]","")

    def _fmt_num(x, nd=2):
        try:
            return f"{float(x):.{nd}f}"
        except Exception:
            return str(x)

    def _idea_score_row(idea):
        j = idea.get("judge", {}) or {}
        return [
            idea.get("rank", "-"),
            (idea.get("title","") or "")[:70],
            _fmt_num(j.get('avg','-'), 2) if isinstance(j.get('avg'), (int,float,str)) else str(j.get('avg','-')),
            f"{(j.get('novelty') or {}).get('score','-')}",
            f"{(j.get('feasibility') or {}).get('score','-')}",
            f"{(j.get('economic_load') or {}).get('score','-')}",
            f"{(j.get('time_to_execute') or {}).get('score','-')}",
        ]

    def _norm_tokens(s: str):
        return re.findall(r"[A-Za-zÅÄÖÆØåäöæø0-9\-']+", (s or "").lower())

    def _idea_text(idea):
        txt = (idea.get("title","") or "") + " " + (idea.get("summary","") or "")
        acts = idea.get("actions") or []
        if isinstance(acts, list):
            txt += " " + " ".join(acts)
        elif isinstance(acts, str):
            txt += " " + acts
        return txt

    packs = packs or []
    by_id = {p.get("pack_id"): p for p in packs}

    def _pretty_pack(pdict):
        if not pdict: return ""
        if pdict.get("header"):
            return f"{_clean_for_pdf(pdict.get('header'))}"
        file = pdict.get("file","")
        chunk = pdict.get("chunk_index","?")
        path = pdict.get("path","")
        return f"{_clean_for_pdf(file or path)} — chunk {chunk}<br/><i>{_clean_for_pdf(path)}</i>"

    def _rank_relevant_packs(idea, packs_list, k=5):
        if not packs_list: return []
        itoks = set(_norm_tokens(_idea_text(idea)))
        if not itoks: return []
        scored = []
        for p in packs_list:
            ptoks = set(_norm_tokens(p.get("text","")))
            if not ptoks: continue
            overlap = len(itoks & ptoks)
            if overlap > 0:
                scored.append((overlap, p))
        scored.sort(key=lambda x: x[0], reverse=True)
        return [p for _, p in scored[:k]]

    styles = getSampleStyleSheet()
    body = styles["BodyText"]; body.leading = 12; body.fontSize = 9
    small = ParagraphStyle("small", parent=body, fontSize=8.5, leading=11)
    heading2 = styles["Heading2"]; heading2.spaceBefore = 6; heading2.spaceAfter = 4

    doc = SimpleDocTemplate(out_path, pagesize=A4)
    elems = [Paragraph(_clean_for_pdf(title), styles["Title"]), Spacer(1, 10)]

    header = ["#", "Idea", "Avg", "Novelty", "Feasibility", "Cost", "Time"]
    rows = [header] + [_idea_score_row(i) for i in ideas]
    tbl = Table(rows, hAlign="LEFT", colWidths=[22, 270, 32, 52, 60, 40, 40])
    tbl.setStyle(TableStyle([
        ("BACKGROUND", (0,0), (-1,0), colors.lightgrey),
        ("GRID", (0,0), (-1,-1), 0.25, colors.grey),
        ("ALIGN", (0,0), (-1,0), "CENTER"),
        ("ALIGN", (0,1), (0,-1), "CENTER"),
        ("ALIGN", (2,1), (-1,-1), "CENTER"),
        ("FONTSIZE", (0,0), (-1,-1), 9),
    ]))
    elems += [tbl, Spacer(1, 12), PageBreak()]

    appendix_rows = []
    for i, idea in enumerate(ideas, start=1):
        j = idea.get("judge", {}) or {}
        elems.append(Paragraph(f"{i}. {_clean_for_pdf(idea.get('title',''))}", heading2))
        elems.append(Paragraph(
            f"<b>Score avg:</b> {_fmt_num(j.get('avg','-'))} — "
            f"N:{_clean_for_pdf(str((j.get('novelty') or {}).get('score','-')))}  "
            f"F:{_clean_for_pdf(str((j.get('feasibility') or {}).get('score','-')))}  "
            f"Cost:{_clean_for_pdf(str((j.get('economic_load') or {}).get('score','-')))}  "
            f"Time:{_clean_for_pdf(str((j.get('time_to_execute') or {}).get('rationale','-')))}",
            body
        ))

        elems.append(Paragraph("<b>Rationales:</b>", body))
        elems.append(Paragraph(f"• Novelty — {_clean_for_pdf((j.get('novelty') or {}).get('rationale',''))}", small))
        elems.append(Paragraph(f"• Feasibility — {_clean_for_pdf((j.get('feasibility') or {}).get('rationale',''))}", small))
        elems.append(Paragraph(f"• Economic load — {_clean_for_pdf((j.get('economic_load') or {}).get('rationale',''))}", small))
        elems.append(Paragraph(f"• Time to execute — {_clean_for_pdf((j.get('time_to_execute') or {}).get('rationale',''))}", small))

        actions = [a for a in (idea.get("actions") or []) if isinstance(a, str) and a.strip()]
        if actions:
            elems.append(Paragraph("<b>Actions (2–6):</b>", body))
            bullets = ListFlowable([ListItem(Paragraph(_clean_for_pdf(a), small), leftIndent=12) for a in actions[:6]],
                                   bulletType="bullet", start="bullet", leftIndent=16)
            elems.append(bullets)

        cited_ids = idea.get("packs_cited_ids", []) or []
        if cited_ids:
            items = []
            for pid in cited_ids:
                p = by_id.get(pid)
                if p:
                    items.append(_pretty_pack(p))
            if items:
                elems.append(Paragraph("<b>Exact sources (model-cited):</b><br/>" + "<br/>".join(f"• {it}" for it in items), small))

        rel_pretty = []
        if packs:
            top = _rank_relevant_packs(idea, packs, k=5)
            for p in top:
                rel_pretty.append(_pretty_pack(p))
        if rel_pretty:
            elems.append(Paragraph("<b>Relevant documents (computed):</b><br/>" + "<br/>".join(f"• {it}" for it in rel_pretty), small))

        appendix_rows.append({
            "title": idea.get("title","Untitled"),
            "cited": [by_id.get(pid) for pid in cited_ids if by_id.get(pid)],
            "rel":   [p for p in (_rank_relevant_packs(idea, packs, k=5) if packs else [])],
        })

        if i < len(ideas):
            elems.append(PageBreak())

    elems.append(PageBreak())
    elems.append(Paragraph("Appendix — Exact sources per idea", styles["Heading1"]))
    elems.append(Spacer(1, 6))
    for idx, row in enumerate(appendix_rows, start=1):
        elems.append(Paragraph(f"{idx}. {_clean_for_pdf(row['title'])}", heading2))
        cited = row["cited"] or []
        rel = row["rel"] or []
        if cited:
            elems.append(Paragraph("<i>Model-cited:</i>", small))
            for p in cited:
                elems.append(Paragraph("• " + _clean_for_pdf(_pretty_pack(p)), small))
        if rel:
            elems.append(Paragraph("<i>Computed relevant (top):</i>", small))
            for p in rel:
                elems.append(Paragraph("• " + _clean_for_pdf(_pretty_pack(p)), small))
        elems.append(Spacer(1, 6))

    doc.build(elems)
