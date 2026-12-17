import json
import tempfile
import unittest
from pathlib import Path
from types import SimpleNamespace
from unittest.mock import Mock, patch

from docx import Document
from pypdf import PdfReader

from app_gui import App
from general_project_pipeline import (
    OllamaClient,
    export_pilot_docx,
    export_pilot_pdf,
    run_pipeline,
)


QUOTE = "The team uses optional checklist reminders."
EXAGGERATION = "The reminders always double on-time submissions."
MISSING = "The intervention improves staff retention."
INVENTED = "The study observed a 92 percent success rate."
UNSOURCED_QUOTE = "The university was awarded a record-breaking grant."
CLAIM_WITHOUT_QUOTE = "Staff can implement this at zero cost."
CAUTION = "We did not measure whether the intervention increases completion."
CHERRY_PICKED = "the intervention increases completion."
VISIBLE_PAST_PREVIEW = "This late statement must not be accepted."
PACK_ID = "unit/notes.md#unit=1::1"
INPUT = f"{QUOTE}\n{CAUTION}" + (" Typical session." * 60) + f" {VISIBLE_PAST_PREVIEW}"


def example():
    return {
        "title": "Checklist reminders before a quiz",
        "target_behavior": "New participants submit the first quiz by its deadline.",
        "intervention": "Send one platform reminder two days before the first quiz deadline.",
        "comparison": "Randomly assign usual platform notifications or reminder at a 1:1 ratio.",
        "metric": "Percentage of assigned participants submitting the first quiz on time.",
        "success_criterion": "At least 5 percentage points higher than usual notifications.",
        "evidence": [
            {"pack_id": PACK_ID, "quote": QUOTE, "claim": QUOTE},
            {"pack_id": PACK_ID, "quote": QUOTE, "claim": EXAGGERATION},
            {"pack_id": PACK_ID, "quote": CHERRY_PICKED, "claim": CHERRY_PICKED},
            {"pack_id": "unit/notes.md#unit=1::2", "quote": INVENTED, "claim": MISSING},
            {"pack_id": PACK_ID, "quote": UNSOURCED_QUOTE},
        ],
        "hypotheses": [CLAIM_WITHOUT_QUOTE],
    }


def text_by_section(text):
    evidence = text.index("Source evidence (verified quotations)")
    hypotheses = text.index("Hypotheses and unverified claims")
    return text[evidence:hypotheses], text[hypotheses:]


class PilotTests(unittest.TestCase):
    def create_materials(self, path):
        folder = Path(path) / "materials"
        (folder / "unit").mkdir(parents=True)
        (folder / "unit/notes.md").write_text(INPUT, encoding="utf-8")
        (folder / "notes.md").write_text("An unrelated document with the same basename.", encoding="utf-8")
        return folder

    def test_grounding_and_both_exports(self):
        with tempfile.TemporaryDirectory() as working_dir:
            folder = self.create_materials(working_dir)
            llm = Mock(spec=OllamaClient)
            llm.generate.return_value = json.dumps({"pilot": example()})
            result = run_pipeline(llm=llm, materials_folder=str(folder), theme="Increase timely submissions")
            llm.generate.assert_called_once()
            self.assertIn(f"PACK {PACK_ID}", llm.generate.call_args.args[0])
            self.assertNotIn(VISIBLE_PAST_PREVIEW, llm.generate.call_args.args[0])
            self.assertNotIn("ideas", result)
            pilot = result["pilot"]
            self.assertEqual([entry["quote"] for entry in pilot["evidence"]], [QUOTE, CHERRY_PICKED])
            self.assertEqual(pilot["evidence"][1]["context"], CAUTION)
            self.assertEqual(pilot["packs_cited_ids"], [PACK_ID])
            self.assertEqual(set(pilot["hypotheses"]), {
                EXAGGERATION, CHERRY_PICKED, MISSING, UNSOURCED_QUOTE, CLAIM_WITHOUT_QUOTE
            })
            self.assertNotIn(INVENTED, repr(pilot))
            pdf, docx = Path(working_dir) / "pilot.pdf", Path(working_dir) / "pilot.docx"
            export_pilot_pdf(pilot, pdf, result["theme"])
            export_pilot_docx(pilot, docx, result["theme"])
            texts = [
                "\n".join(page.extract_text() for page in PdfReader(pdf).pages),
                "\n".join(p.text for p in Document(docx).paragraphs),
            ]
            for text in texts:
                compact = " ".join(text.split())
                for heading in ("Target behavior", "Intervention", "Comparison", "Metric", "Success criterion"):
                    self.assertIn(f"{heading}:", compact)
                evidence, hypotheses = text_by_section(compact)
                self.assertIn(QUOTE, evidence)
                self.assertIn(CAUTION, evidence)
                self.assertIn("unit/notes.md", evidence)
                for expected in (EXAGGERATION, MISSING, UNSOURCED_QUOTE, CLAIM_WITHOUT_QUOTE):
                    self.assertNotIn(expected, evidence)
                    self.assertIn(expected, hypotheses)

    def test_missing_quote_wrong_pack_and_hidden_text_do_not_create_evidence(self):
        with tempfile.TemporaryDirectory() as working_dir:
            folder = self.create_materials(working_dir)
            pilot = example()
            pilot["evidence"] = [
                {"pack_id": PACK_ID, "quote": "", "claim": CLAIM_WITHOUT_QUOTE},
                {"pack_id": "notes.md#unit=1::1", "quote": QUOTE, "claim": QUOTE},
                {"pack_id": PACK_ID, "quote": VISIBLE_PAST_PREVIEW},
            ]
            pilot["hypotheses"] = []
            llm = Mock(spec=OllamaClient)
            llm.generate.return_value = json.dumps({"pilot": pilot})
            result = run_pipeline(llm=llm, materials_folder=str(folder))
            self.assertEqual(result["pilot"]["packs_cited_ids"], [])
            self.assertEqual(result["pilot"]["evidence"], [])
            self.assertEqual(set(result["pilot"]["hypotheses"]), {CLAIM_WITHOUT_QUOTE, QUOTE, VISIBLE_PAST_PREVIEW})

    def test_missing_design_field_gives_actionable_error(self):
        with tempfile.TemporaryDirectory() as working_dir:
            folder = self.create_materials(working_dir)
            llm = Mock(spec=OllamaClient)
            pilot = example()
            pilot["success_criterion"] = "  "
            llm.generate.return_value = json.dumps({"pilot": pilot})
            with self.assertRaisesRegex(ValueError, "omitted: Success criterion"):
                run_pipeline(llm=llm, materials_folder=str(folder))

    def test_vague_success_criterion_is_not_exported_as_a_testable_pilot(self):
        with tempfile.TemporaryDirectory() as working_dir:
            folder = self.create_materials(working_dir)
            llm = Mock(spec=OllamaClient)
            pilot = example()
            pilot["success_criterion"] = "It works much better than the comparison."
            llm.generate.return_value = json.dumps({"pilot": pilot})
            with self.assertRaisesRegex(ValueError, "numeric threshold"):
                run_pipeline(llm=llm, materials_folder=str(folder))

    def test_old_citation_ids_are_not_auto_filled_in_ideas_mode(self):
        with tempfile.TemporaryDirectory() as working_dir:
            folder = self.create_materials(working_dir)
            idea = {
                "title": "Compare two reminder schedules",
                "summary": "The reminder may change participation.",
                "actions": ["Deliver a reminder", "Measure quiz submissions"],
                "packs_cited": [PACK_ID],
            }
            judgment = {"novelty": {"score": 4}, "feasibility": {"score": 3}}
            llm = Mock(spec=OllamaClient)
            llm.generate.side_effect = [json.dumps({"ideas": [idea]}), json.dumps(judgment)]
            result = run_pipeline(llm=llm, materials_folder=str(folder), mode="ideas")
            self.assertEqual(result["ideas"][0]["packs_cited_ids"], [])
            self.assertEqual(result["ideas"][0]["packs_cited"], [])
            self.assertEqual(result["ideas"][0]["evidence"], [])

    def test_gui_run_and_export_callbacks(self):
        with tempfile.TemporaryDirectory() as working_dir:
            folder = self.create_materials(working_dir)
            paths = [str(Path(working_dir) / filename) for filename in ("pilot.pdf", "pilot.docx")]
            gui = SimpleNamespace(
                var_folder=Mock(get=lambda: str(folder)),
                var_theme=Mock(get=lambda: "Submission"),
                var_model=Mock(get=lambda: "fixture"),
                txt_desc=Mock(get=lambda *_args: "Try a reminder"),
                var_temp=Mock(get=lambda: 0.2),
                var_topp=Mock(get=lambda: 0.9),
                var_topk=Mock(get=lambda: 40),
                var_rpen=Mock(get=lambda: 1.1),
                var_miro=Mock(get=lambda: False),
                var_blue=Mock(get=lambda: False),
                _set_running=Mock(),
                _set_progress=Mock(),
                _log=Mock(),
                after=lambda _ms, func, *args: func(*args),
            )
            gui._export_pilot = lambda *args: App._export_pilot(gui, *args)
            llm = Mock(spec=OllamaClient)
            llm.generate.return_value = json.dumps({"pilot": example()})
            with (
                patch("app_gui.ctk.DoubleVar", return_value=gui.var_temp),
                patch("app_gui.ctk.IntVar", return_value=gui.var_topk),
                patch("app_gui.ctk.BooleanVar", return_value=gui.var_blue),
                patch("app_gui.OllamaClient", return_value=llm),
                patch("app_gui.threading.Thread", side_effect=lambda *, target, daemon: Mock(start=target)),
                patch("app_gui.fd.asksaveasfilename", side_effect=paths),
                patch("app_gui.mb.showinfo"),
                patch("app_gui.mb.showerror") as showerror,
            ):
                App._run_clicked(gui)
                App._export_pdf_clicked(gui)
                App._export_docx_clicked(gui)
                showerror.assert_not_called()
            for path in paths:
                self.assertTrue(Path(path).is_file())
            self.assertEqual(gui.results["pilot"]["title"], example()["title"])
