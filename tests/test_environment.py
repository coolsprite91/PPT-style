import unittest
from unittest.mock import patch

from tests.support import Sandbox
import env_probe
import output_guard


class EnvironmentTests(Sandbox):
    def test_font_alias_equivalent_and_fallback(self):
        for fonts, expected in [(["微软雅黑"], "微软雅黑"), (["苹方"], "苹方"), (["Arial"], "Arial")]:
            with self.subTest(fonts=fonts):
                result = env_probe.resolve_safe_font("Microsoft YaHei", fonts)
                self.assertEqual(result["resolved_font"], expected)
                self.assertTrue(result["mapped"])

    @patch.object(env_probe, "_find_real_pythons", return_value=[])
    @patch.object(env_probe, "_scan_installed_fonts", return_value=["Arial"])
    def test_degradation_priority_and_confirmation(self, fonts, pythons):
        for writable, has_lib, tier in [(True, True, "FULL"), (True, False, "TIER1_LIGHT"),
                                        (False, True, "TIER2_SANDBOX"), (False, False, "TIER2_SANDBOX")]:
            with self.subTest(tier=tier, has_lib=has_lib), \
                    patch.object(env_probe, "_check_dir_writable_no_create", return_value=writable), \
                    patch("importlib.util.find_spec", return_value=object() if has_lib else None):
                result = env_probe.probe_environment()
                self.assertEqual(result["degradation_tier"], tier)
                notice = result["degradation_notice"]
                if tier == "FULL":
                    self.assertIsNone(notice)
                else:
                    self.assertEqual(notice["level"], tier)
                    lines = notice["formatted_message"].splitlines()
                    self.assertEqual(len(lines), 3)
                    for line, key in zip(lines, ("reason", "impact", "confirm_question")):
                        self.assertIn(notice[key], line)
        self.assertFalse(self.data.exists())


class GuardTests(unittest.TestCase):
    def test_internal_details_are_rejected(self):
        result = output_guard.check_reply_text("snapshot_diff.py <a:r> #112233")
        self.assertFalse(result["ok"])
        self.assertEqual({v["code"] for v in result["violations"]},
                         {"INTERNAL_FILE_LEAK", "XML_JARGON_LEAK", "HEX_COLOR_LEAK"})

    def test_question_count_and_limit(self):
        questions = "\n".join(f"{i}. 选哪种？ A. 圆 B. 方" for i in range(1, 7))
        result = output_guard.check_reply_text(questions)
        self.assertEqual(result["detected_question_count"], 6)
        self.assertEqual({v["code"] for v in result["violations"]},
                         {"TOO_MANY_QUESTIONS", "MISSING_QUESTION_COUNT"})
        self.assertTrue(output_guard.check_reply_text("共 1 个问题\n1. 选哪种？ A. 圆 B. 方")["ok"])

    def test_sanitize_preserves_typography(self):
        text = "2099年1月，比例 25%，标题 24pt"
        self.assertFalse(output_guard.sanitize_rule_text(text)["ok"])
        result = output_guard.sanitize_rule_text(text, auto_abstract=True)
        self.assertEqual(result["sanitized_text"], "[时间]，比例 [具体数值与单位]，标题 24pt")
        self.assertTrue(output_guard.sanitize_rule_text(result["sanitized_text"])["ok"])
