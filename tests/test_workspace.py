from pathlib import Path

from tests.support import Sandbox, make_deck
import workspace_manager as workshop


class WorkspaceTests(Sandbox):
    def test_lane_boundaries_and_overrides(self):
        cases = [
            # pages, tier, clear scope, explicit lane, expected lane
            (1, 1, True, None, "fast"), (3, 2, True, None, "fast"),
            (4, 3, True, None, "standard"), (None, 1, True, None, "standard"),
            (2, 1, False, None, "standard"), (0, 1, True, None, "standard"),
            (10, 4, True, None, "fast"), (None, 5, False, None, "fast"),
            (1, 4, True, "standard", "standard"), (9, 1, False, "fast", "fast"),
        ]
        for pages, tier, clear, explicit, expected in cases:
            with self.subTest(pages=pages, tier=tier, clear=clear, explicit=explicit):
                result = workshop.recommend_lane(pages, tier, clear, explicit)
                self.assertEqual(result["recommended_lane"], expected)
                self.assertEqual(result["pause_points"], 1 if expected == "fast" else 2)

    def test_resolve_combo_forwards_lane_options(self):
        for args, expected in [(("--pages", 4), "standard"), (("--pages", 4, "--tier", 5), "fast"),
                               (("--pages", 2, "--lane", "standard"), "standard")]:
            with self.subTest(args=args):
                result = self.cli("workspace_manager.py", "profile", "resolve-combo", *args)
                self.assertEqual(result["status"], "COMBO_RESOLVED")
                self.assertEqual(result["lane_recommendation"]["recommended_lane"], expected)

    def test_uploaded_collaboration_copy_and_duplicate(self):
        init = workshop.init_workshop(str(self.root), False, self.data)
        self.assertEqual(init["status"], "INITIALIZED")
        work = Path(init["workshop_dir"])
        src = make_deck(self.root / "input.pptx", pages=6)
        args = (work, str(src), "partial_collab", "2-6", False, self.data)
        entry = workshop.intake_file(*args, copy_mode="reference", from_upload=True)
        self.assertEqual(entry["status"], "ARCHIVED")
        self.assertEqual(entry["storage_mode"], "copy")
        self.assertEqual(entry["selected_slides"], [2, 3, 4, 5, 6])
        self.assertTrue(entry["module_l1_eligible"])
        archived = Path(entry["path"])
        self.assertIn(work, archived.parents)
        self.assertEqual(archived.read_bytes(), src.read_bytes())
        self.assertEqual(workshop.intake_file(*args)["status"], "DUPLICATE_SKIPPED")
