import json
from unittest.mock import patch
from zipfile import ZipFile

from pptx import Presentation

from tests.support import Sandbox, make_deck
import pptx_inspector as inspector


class InspectorTests(Sandbox):
    def test_both_triage_commands_classify_without_modifying_inputs(self):
        folder = self.root / "samples"
        folder.mkdir()
        personal = make_deck(folder / "single.pptx", pages=3)
        make_deck(folder / "mixed.pptx", pages=3, speakers=("甲组", "乙组", "甲组"))
        make_deck(folder / "blank.pptx", pages=0)
        old = self.root / "legacy.ppt"
        old.write_bytes(b"synthetic legacy input")
        before = {p.name: p.read_bytes() for p in folder.iterdir()}
        for script in ("pptx_inspector.py", "workspace_manager.py"):
            with self.subTest(script=script):
                result = self.cli(script, "triage", "--path", folder, "--path", old)
                self.assertEqual(result["status"], "TRIAGED")
                self.assertEqual(result["total_scanned"], 4)
                for key, name in [("green_likely_personal", personal.name),
                                  ("yellow_suspected_collab", "mixed.pptx"),
                                  ("gray_template", "blank.pptx"), ("needs_attention", old.name)]:
                    self.assertEqual([item["file"] for item in result[key]], [name])
                self.assertEqual(result["needs_attention"][0]["status"], "NEEDS_USER_CONVERT")
                self.assertIn("汇报人", result["yellow_suspected_collab"][0]["triage_reason"])
                for token in ("mixed.pptx", "A.", "B.", "C."):
                    self.assertIn(token, result["human_triage_prompt"])
        self.assertEqual(before, {p.name: p.read_bytes() for p in folder.iterdir()})

    def test_filename_signal_requires_six_pages(self):
        path = self.root / "汇总.pptx"
        for pages, expected in [(5, "green_likely_personal"), (6, "yellow_suspected_collab")]:
            make_deck(path, pages=pages)
            result = inspector.triage_paths([str(path)])
            self.assertEqual(len(result[expected]), 1)
            self.assertEqual(bool(result["human_triage_prompt"]), pages == 6)

    def test_scan_reports_synthetic_media_and_tables(self):
        src = make_deck(self.root / "sample.pptx", pages=3, color="blue", table=True)
        summary = self.cli("pptx_inspector.py", "scan", "--pptx", src)["summary"]
        self.assertEqual(summary["total_decks_scanned"], 1)
        self.assertEqual(summary["carrier_counts"]["tables"], 3)
        self.assertEqual(summary["carrier_counts"]["pictures"], 3)
        self.assertTrue(summary["l3_visual_skins"])

    def test_extract_master_preserves_layouts_and_removes_content(self):
        src = make_deck(self.root / "source.pptx", pages=2, color="blue", notes="讲解图案")
        original = src.read_bytes()
        out = self.root / "blank.pptx"
        tokens = self.root / "tokens.json"
        result = self.cli("pptx_inspector.py", "extract-master", "--src", src,
                          "--out", out, "--tokens-out", tokens)
        self.assertEqual(result["status"], "EXTRACTED")
        self.assertEqual(src.read_bytes(), original)
        template = Presentation(str(out))
        self.assertEqual(len(template.slides), 0)
        self.assertEqual([layout.name for layout in template.slide_layouts],
                         [layout.name for layout in Presentation(str(src)).slide_layouts])
        with ZipFile(out) as archive, ZipFile(src) as source:
            self.assertFalse(any(p.startswith(("ppt/slides/", "ppt/notesSlides/", "ppt/media/"))
                                 for p in archive.namelist()))
            for part in ("ppt/slideMasters/slideMaster1.xml", "ppt/theme/theme1.xml"):
                self.assertEqual(archive.read(part), source.read(part))
        values = json.loads(tokens.read_text(encoding="utf-8"))
        self.assertEqual(values["slide_size_in"], [12, 7])
        self.assertEqual(values["template_path"], str(out))
        self.assertEqual(values["theme_tokens"], result["theme_tokens"])
        # Inspector normalizes type sizes to a 13.333-inch-wide canvas.
        self.assertEqual(values["theme_tokens"]["title_size_pt"], round(24 * 13.333 / 12, 1))

    def test_missing_source_is_an_error(self):
        out = self.root / "absent.pptx"
        result = self.cli("pptx_inspector.py", "extract-master", "--src", self.root / "missing.pptx",
                          "--out", out, code=2)
        self.assertEqual(result["status"], "ERROR")
        self.assertFalse(out.exists())

    def test_missing_library_only_references_source(self):
        src = make_deck(self.root / "source.pptx")
        out = self.root / "template.pptx"
        with patch("importlib.util.find_spec", return_value=None):
            result = inspector.extract_clean_master_pptx(str(src), str(out))
        self.assertEqual(result["status"], "FALLBACK_REFERENCE")
        self.assertEqual(result["template_path"], str(src))
        self.assertFalse(out.exists())
