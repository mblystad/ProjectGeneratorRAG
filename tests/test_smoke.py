import json
import os
import tempfile
import unittest
from pathlib import Path
from unittest.mock import Mock, patch

from docx import Document
from pypdf import PdfReader
from reportlab.pdfgen import canvas

from general_project_pipeline import (
    OllamaClient,
    export_ideas_docx,
    export_ideas_pdf,
    run_pipeline,
)


class SmokeTests(unittest.TestCase):
    def test_gui_entry_point_imports(self):
        from app_gui import App

        self.assertTrue(callable(App))

    def test_document_to_report(self):
        with tempfile.TemporaryDirectory() as directory:
            root = Path(directory)
            materials = root / "materials"
            materials.mkdir()
            (materials / "notes.txt").write_text("Student orientation checklist", encoding="utf-8")
            (materials / "notes.md").write_text("Student practice quiz", encoding="utf-8")
            source_pdf = canvas.Canvas(str(materials / "source.pdf"))
            source_pdf.drawString(72, 700, "Student reminders increase timely submission.")
            source_pdf.save()

            idea = {
                "title": "Compare reminder schedules",
                "summary": "Student reminders increase timely submission.",
                "actions": ["Send a reminder", "Count timely submissions"],
                "evidence": [{
                    "pack_id": "source.pdf#unit=1::1",
                    "quote": "Student reminders increase timely submission.",
                }],
            }
            judgement = {
                key: {"score": score, "rationale": "Fixture"}
                for key, score in zip(
                    ("novelty", "feasibility", "economic_load", "time_to_execute"),
                    (4, 3, 4, 3),
                )
            }

            def response(data):
                return Mock(**{"json.return_value": {"response": json.dumps(data)}})

            with (
                patch.dict(os.environ, {"OLLAMA_HOST": "127.0.0.1:11435"}),
                patch("general_project_pipeline.requests.post", side_effect=[
                    response({"ideas": [idea]}), response(judgement)
                ]) as post,
            ):
                result = run_pipeline(materials_folder=str(materials), program_theme="Student reminders", mode="ideas")

            self.assertEqual([call.args[0] for call in post.call_args_list],
                             ["http://127.0.0.1:11435/api/generate"] * 2)
            self.assertIn(idea["summary"].rstrip("."), post.call_args_list[0].kwargs["json"]["prompt"])
            self.assertEqual({p["source_id"] for p in result["packs"]},
                             {"source.pdf#unit=1", "notes.txt#unit=1", "notes.md#unit=1"})
            self.assertEqual(result["ideas"][0]["packs_cited_ids"], ["source.pdf#unit=1::1"])
            self.assertEqual(result["ideas"][0]["judge"]["avg"], 3.5)
            pdf_file, docx_file = root / "ideas.pdf", root / "ideas.docx"
            export_ideas_pdf(result["ideas"], str(pdf_file), result["theme"], packs=result["packs"])
            export_ideas_docx(result["ideas"], str(docx_file), result["theme"], packs=result["packs"])
            self.assertIn("Compare reminder schedules",
                          " ".join(page.extract_text() for page in PdfReader(pdf_file).pages))
            self.assertIn("Student reminders", Document(docx_file).paragraphs[0].text)

    def test_missing_materials_does_not_contact_ollama(self):
        with tempfile.TemporaryDirectory() as directory:
            client = Mock(spec=OllamaClient)
            with self.assertRaisesRegex(ValueError, "No readable"):
                run_pipeline(llm=client, materials_folder=directory)
            client.generate.assert_not_called()


if __name__ == "__main__":
    unittest.main()
