from tests.support import Sandbox, make_deck
import snapshot_diff as diff


class DiffTests(Sandbox):
    def compare(self, before, after):
        base = make_deck(self.root / "base.pptx", **before)
        edited = make_deck(self.root / "edited.pptx", **after)
        return diff.compare_pair_files(str(base), str(edited))

    def test_facts_replaced_image_and_minor_edits_stay_out_of_checklist(self):
        result = self.compare(dict(notes="圆形", color="red"),
                              dict(body="圆形有 13 个", notes="方形", color="blue", size=17, moved=2))
        self.assertEqual(result["status"], "CHANGES_DETECTED")
        self.assertCountEqual([item["kind"] for item in result["factual_or_local_changes"]],
                              ["正文增删改", "备注变化", "配图变化", "字号调整", "版面位置移动"])
        self.assertTrue(1 <= len(result["factual_summary"]) <= 3)
        self.assertTrue(result["no_rule_candidates"])
        self.assertEqual(result["rule_candidate_changes"], [])
        checklist = result["confirmation_checklist"]
        self.assertEqual([c["item_no"] for c in checklist], [0])
        self.assertIn("全部不记入长期风格", checklist[0]["label"])

    def test_add_or_clear_notes_is_distinct_from_rewording(self):
        for old, new, action in [("", "口播", "新增"), ("口播", "", "清空")]:
            with self.subTest(action=action):
                result = self.compare(dict(notes=old), dict(notes=new, body="圆形有 13 个"))
                self.assertEqual([c["kind"] for c in result["factual_or_local_changes"]], ["正文增删改"])
                choice, candidate = result["confirmation_checklist"]
                self.assertEqual(choice["item_no"], 0)
                self.assertEqual(candidate["kind"], "备注变化")
                self.assertIn(action, candidate["summary"])

    def test_structural_and_major_style_changes_reach_checklist(self):
        result = self.compare(dict(table=True), dict(moved=3, size=14))
        self.assertEqual(result["structural_deletions"][0]["deleted_element"], "表格")
        self.assertCountEqual([c["kind"] for c in result["confirmation_checklist"][1:]],
                              ["结构删改", "字号调整", "版面位置移动"])

    def test_checklist_caps_candidates_without_losing_raw_changes(self):
        result = self.compare(dict(pages=5), dict(pages=5, notes="提示"))
        self.assertEqual(len(result["changes"]), 5)
        self.assertEqual(len(result["rule_candidate_changes"]), 3)
        self.assertEqual([c["item_no"] for c in result["confirmation_checklist"]], [0, 1, 2, 3])
        repeated = result["changes"][:1] * 4 + result["changes"]
        self.assertEqual(diff.partition_changes(repeated)["rule_candidate_changes"],
                         result["rule_candidate_changes"])

    def test_equivalent_decks_have_no_changes(self):
        result = self.compare(dict(pages=2), dict(pages=2))
        self.assertEqual(result["status"], "NO_CHANGES_DETECTED")
        self.assertEqual(result["ignored_save_side_effect_slides"], [1, 2])

    def test_text_lock_detects_word_and_sign_edits(self):
        path = make_deck(self.root / "lock.pptx", body="比例 +12%")
        texts = ["图形练习 1", "比例 +12%", "蓝色与橙色分别标出两组图形，按行展示排列顺序。"]
        self.assertTrue(diff.verify_text_lock(texts, str(path))["ok"])
        for changed, text_ok, numbers_ok in [("占比 +12%", False, True), ("比例 -12%", True, False)]:
            result = diff.verify_text_lock([texts[0], changed, texts[2]], str(path))
            self.assertFalse(result["ok"])
            self.assertEqual(result["text_channel_ok"], text_ok)
            self.assertEqual(result["numeric_channel_ok"], numbers_ok)
