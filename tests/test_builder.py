from unittest.mock import Mock, patch
from zipfile import ZipFile

from pptx import Presentation
from pptx.util import Inches

from tests.support import Sandbox, make_deck
import env_probe
import pptx_builder as builder
import snapshot_diff as diff


class BuilderTests(Sandbox):
    def setUp(self):
        super().setUp()
        fonts = patch.object(env_probe, "_scan_installed_fonts", return_value=["Arial"])
        fonts.start()
        self.addCleanup(fonts.stop)
        self.output = self.root / "draft.pptx"

    def test_missing_dependency_needs_consent_and_writes_nothing(self):
        with patch("importlib.util.find_spec", return_value=None):
            result = builder.build_pptx({}, str(self.output))
        self.assertEqual(result["status"], "NEEDS_OPTIONAL_INSTALL")
        self.assertEqual(result["fallback_mode"], "TEXT_DRAFT_ONLY")
        self.assertIn(result["degradation_notice"]["confirm_question"], result["human_hint"])
        self.assertFalse(self.output.exists())

    def test_overflow_stops_before_output_or_snapshot(self):
        plan = {"replace_slides": [{"slide_no": 7, "blocks": [{"text": "图形" * 5000}]}]}
        result = builder.build_pptx(plan, str(self.output), mode="patch")
        self.assertEqual(result["status"], "OVERFLOW_DETECTED")
        self.assertEqual(result["overflow_pages"][0]["slide_no"], 7)
        self.assertFalse(self.output.exists())
        self.assertFalse(self.data.exists())

    def test_locked_file_uses_next_available_version(self):
        prs = Mock()
        prs.save.side_effect = [PermissionError, PermissionError, None]
        path, incremented = builder._save_with_lock_fallback(prs, self.output)
        self.assertTrue(incremented)
        self.assertEqual(path.name, "draft-v3.pptx")
        self.assertEqual(prs.save.call_count, 3)

    def test_preview_uses_supplied_canvas_and_editable_table(self):
        template = make_deck(self.root / "template.pptx", pages=0)
        result = builder.build_pptx({"template_pptx": str(template)}, str(self.output), mode="preview")
        self.assertEqual(result["status"], "BUILT")
        prs = Presentation(str(self.output))
        self.assertEqual((prs.slide_width, prs.slide_height), (Inches(12), Inches(7)))
        self.assertEqual(len(prs.slides), 1)
        shapes = prs.slides[0].shapes
        self.assertIn("纯视觉皮肤预览", shapes[0].text)
        self.assertTrue(any(s.has_table for s in shapes))

    def test_patch_and_review_keep_only_human_edits_in_cumulative_diff(self):
        plan = {"slides": [{"title": title} for title in ("圆形", "方形", "星形")]}
        first = builder.build_pptx(plan, str(self.output))
        self.assertTrue(first["snapshot_saved"])
        self.assertEqual(diff.extract_doc_id(self.output), first["doc_id"])
        prs = Presentation(str(self.output))
        prs.slides[0].notes_slide.notes_text_frame.text = "先讲圆形"
        prs.save(str(self.output))

        # One replacement per save. Reopen before inserting (see tests/README.md).
        replaced = self.root / "replaced.pptx"
        edits = {"replace_slides": [{"slide_no": 2, "title": "矩形"}]}
        result = builder.build_pptx(edits, str(replaced), mode="patch", base_pptx_str=str(self.output))
        self.assertEqual(result["doc_id"], first["doc_id"])
        self.assertEqual(result["captured_prior_human_rev"]["rev_id"], "R2")
        middle = Presentation(str(replaced))
        self.assertEqual([s.shapes[0].text for s in middle.slides], ["圆形", "矩形", "星形"])

        revised = self.root / "next.pptx"
        insert = {"insert_after_slide": 1, "slides": [{"title": "菱形"}]}
        builder.build_pptx(insert, str(revised), mode="patch", base_pptx_str=str(replaced))
        for path in (replaced, revised):
            with ZipFile(path) as deck:
                self.assertEqual(len(deck.namelist()), len(set(deck.namelist())))
        prs = Presentation(str(revised))
        self.assertEqual([s.shapes[0].text for s in prs.slides], ["圆形", "菱形", "矩形", "星形"])
        self.assertEqual(prs.slides[0].notes_slide.notes_text_frame.text, "先讲圆形")
        prs.slides[3].notes_slide.notes_text_frame.text = "最后讲星形"
        prs.save(str(revised))

        latest = self.cli("snapshot_diff.py", "diff", "--pptx", revised, "--mode", "latest", "--mark-reviewed")
        self.assertEqual(latest["reviewed_rev_id"], "R5")
        self.assertEqual([c["human_slide"] for c in latest["rule_candidate_changes"]], [4])
        self.assertEqual(diff.diff_against_snapshot(str(revised))["status"], "NO_CHANGES_DETECTED")
        total = diff.diff_against_snapshot(str(revised), mode="cumulative_human")
        self.assertEqual([r["rev_id"] for r in total["excluded_ai_revisions"]], ["R1", "R3", "R4"])
        self.assertEqual([r["rev_id"] for r in total["rounds"]], ["R2", "R5"])
        self.assertEqual([(c["human_slide"], c["kind"]) for c in total["changes"]],
                         [(1, "备注变化"), (4, "备注变化")])
