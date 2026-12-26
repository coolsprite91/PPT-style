import json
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

    def check_batch(self, replacements, expected, *, after=1, insert=""):
        def page(title):
            return {"title": title, "notes": "note-" + title}

        first = builder.build_pptx({"slides": [page(t) for t in "ABC"]}, str(self.output))
        original = self.output.read_bytes()
        revised = self.root / "batch.pptx"
        plan = {
            "replace_slides": [dict(page(title), slide_no=n) for n, title in replacements],
            "insert_after_slide": after,
            "slides": [page(t) for t in insert],
        }
        result = builder.build_pptx(plan, str(revised), mode="patch", base_pptx_str=str(self.output))
        self.assertEqual(result["status"], "BUILT")
        self.assertEqual(result["doc_id"], first["doc_id"])
        self.assertEqual(self.output.read_bytes(), original)
        with ZipFile(revised) as archive:
            parts = archive.namelist()
            self.assertEqual(len(parts), len(set(parts)), "duplicate PPTX parts")
            self.assertEqual(sum(p.startswith("ppt/slides/slide") for p in parts), len(expected))
        # Read back through both python-pptx and the independent XML snapshot reader.
        slides = Presentation(str(revised)).slides
        self.assertEqual(result["slide_count"], len(expected))
        self.assertEqual([s.shapes[0].text for s in slides], list(expected))
        original_ids = [s.slide_id for s in Presentation(str(self.output)).slides]
        final_ids = [s.slide_id for s in slides]
        self.assertEqual(final_ids[:after] + final_ids[after + len(insert):], original_ids)
        self.assertEqual(len(set(final_ids)), len(expected))
        self.assertEqual([s.notes_slide.notes_text_frame.text for s in slides],
                         ["note-" + title for title in expected])
        self.assertEqual([s.title for s in diff.extract_semantic_slides(revised)], list(expected))

    def test_replace_and_insert_in_one_patch(self):
        self.check_batch([(2, "X")], "AYXC", insert="Y")

    def test_replace_adjacent_slides_in_one_patch(self):
        self.check_batch([(2, "X"), (3, "Z")], "AXZ")

    def test_unsorted_replacements_and_insert_boundaries(self):
        for after, expected in [(0, "UVXBZ"), (2, "XBUVZ"), (3, "XBZUV")]:
            with self.subTest(after=after):
                self.check_batch([(3, "Z"), (1, "X")], expected, after=after, insert="UV")

    def test_replacements_use_original_bounds_and_last_edit_wins(self):
        self.check_batch([(2, "W"), (4, "Q"), (2, "X"), (0, "R")], "AXCY", after=3, insert="Y")

    def test_cli_can_patch_an_already_patched_deck_with_media(self):
        source = make_deck(self.root / "media.pptx", pages=3, color="red", table=True)
        picture = next(s.image.blob for s in Presentation(str(source)).slides[1].shapes
                       if hasattr(s, "image"))
        blueprint = self.root / "edits.json"
        for step, last, expected in [(1, 3, ["X1", "Y1", "图形练习 2", "Z1"]),
                                     (2, 4, ["X2", "Y2", "Y1", "图形练习 2", "Z2"])]:
            output = self.root / f"round-{step}.pptx"
            blueprint.write_text(json.dumps({
                "replace_slides": [{"target_slide_no": last, "title": f"Z{step}"},
                                   {"slide_no": 1, "title": f"X{step}"}],
                "insert_after_slide": 1,
                "slides": [{"title": f"Y{step}"}],
            }), encoding="utf-8")
            result = self.cli("pptx_builder.py", "build", "--mode", "patch", "--base-pptx",
                              source, "--blueprint", blueprint, "--out", output)
            self.assertEqual(result["status"], "BUILT")
            slides = Presentation(str(output)).slides
            self.assertEqual([s.shapes[0].text for s in slides], expected)
            untouched = slides[len(expected) - 2]
            self.assertEqual([s.image.blob for s in untouched.shapes if hasattr(s, "image")], [picture])
            self.assertEqual([s.table.cell(0, 0).text for s in untouched.shapes if s.has_table], ["图案"])
            source = output

    def test_patch_and_review_keep_only_human_edits_in_cumulative_diff(self):
        plan = {"slides": [{"title": title} for title in ("圆形", "方形", "星形")]}
        first = builder.build_pptx(plan, str(self.output))
        self.assertTrue(first["snapshot_saved"])
        self.assertEqual(diff.extract_doc_id(self.output), first["doc_id"])
        prs = Presentation(str(self.output))
        prs.slides[0].notes_slide.notes_text_frame.text = "先讲圆形"
        prs.save(str(self.output))

        # Simulate two separate AI turns between human edits.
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
