import os
from pathlib import Path

from tests.support import ROOT, Sandbox

NAME = "ppt-style-lab"
VERSION = (ROOT / "VERSION").read_text(encoding="utf-8").strip()


class InstallationTests(Sandbox):
    def install(self, *options):
        return self.cli(ROOT / "install.py", "--user-home", self.home, *options)

    def test_public_identity_and_version(self):
        skill = (ROOT / "SKILL.md").read_text(encoding="utf-8")
        header = skill.split("---", 2)[1]
        fields = dict(line.split(": ", 1) for line in header.strip().splitlines())
        self.assertEqual(fields["name"], NAME)
        self.assertEqual("V" + fields["version"], VERSION)
        for key in ("display_name", "display_name_en", "description_zh", "description_en"):
            self.assertTrue(fields[key].strip())
        for path in [ROOT / "README.md", ROOT / "SKILL.md", *ROOT.glob("references/*.md")]:
            text = path.read_text(encoding="utf-8")
            with self.subTest(file=path.name):
                title = next(line for line in text.splitlines() if line.startswith("# "))
                self.assertIn(VERSION, title)
                if path.parent == ROOT:
                    self.assertIn(NAME, text)
                    self.assertNotIn("全小写 `ppt-style`", text)
                    self.assertNotIn("统一为小写 `ppt-style`", text)
        for wrapper in ("install_mac.command", "install_windows.bat"):
            text = (ROOT / wrapper).read_text(encoding="utf-8")
            self.assertIn("install.py", text)
            self.assertIn("检查 PPT-style 是否就绪", text)

    def test_fallback_and_reinstall_keep_profiles_outside_skill(self):
        first = self.install()
        dest = self.home / ".agents" / "skills" / NAME
        self.assertTrue(first["fallback_used"])
        self.assertEqual(first["installed_paths"], [str(dest)])
        self.assertEqual(first["skill_name"], NAME)
        self.assertEqual(first["version"], VERSION)
        self.assertTrue((dest / "SKILL.md").is_file())
        self.assertFalse((dest / "tests").exists())
        profile = self.data / "profiles" / "marker"
        profile.parent.mkdir(parents=True)
        profile.write_bytes(b"keep")
        again = self.install()
        self.assertFalse(again["fallback_used"])
        backup = Path(again["backup_path"])
        self.assertEqual(backup.parent, self.data / "backups")
        self.assertTrue((backup / "SKILL.md").is_file())
        self.assertEqual(self.install("--uninstall")["status"], "UNINSTALLED")
        self.assertEqual(profile.read_bytes(), b"keep")
        self.assertFalse(self.install("--status")["installed"])
        self.assertEqual(self.install("--uninstall")["status"], "NOT_INSTALLED")

    def test_default_data_directory_and_multi_client_install(self):
        # Exercise the real default even when the calling shell sets PPT_STYLE_HOME.
        del os.environ["PPT_STYLE_HOME"]
        clients = [self.home / ".agents", self.home / ".claude"]
        for client in clients:
            client.mkdir()
        targets = [p / "skills" / NAME for p in clients]
        result = self.install()
        self.assertEqual(result["installed_paths"], list(map(str, targets)))
        self.assertEqual(result["install_modes"], ["copy", "copy"])
        backups = self.install("--uninstall")["backup_paths"]
        self.assertEqual(len(backups), 2)
        for backup in backups:
            self.assertEqual(Path(backup).parent, self.data / "backups")
            self.assertTrue((Path(backup) / "VERSION").is_file())

    def test_uninstall_legacy_only_preserves_unrelated_skill(self):
        target = self.root / "skills"
        other = target / "ppt-style-extra"
        other.mkdir(parents=True)
        for legacy in ("ppt-style", "PPT-style"):
            with self.subTest(legacy=legacy):
                (target / legacy).mkdir()
                result = self.install("--target-dir", target, "--uninstall")
                self.assertEqual(result["removed_from"], [str(target / legacy)])
                self.assertEqual(list(target.iterdir()), [other])

    def test_legacy_status_upgrade_and_uninstall_in_custom_directories(self):
        other = self.home / ".cursor" / "skills"
        other.mkdir(parents=True)
        custom = self.root / "custom data"
        for i, legacy in enumerate(("ppt-style", "PPT-style")):
            with self.subTest(legacy=legacy):
                target = self.root / f"target {i}"
                flags = ("--target-dir", target, "--home-dir", custom)
                old = target / legacy
                old.mkdir(parents=True)
                (old / "VERSION").write_bytes(b"legacy")
                found = self.install(*flags, "--status")["installations"]
                self.assertEqual([item["dir_name"] for item in found], [legacy])
                result = self.install(*flags)
                self.assertEqual(result["installed_path"], str(target / NAME))
                self.assertEqual([p.name for p in target.iterdir()], [NAME])
                backup = Path(result["backup_path"])
                self.assertEqual(backup.parent, custom / "backups")
                self.assertEqual((backup / "VERSION").read_bytes(), b"legacy")
                found = self.install(*flags, "--status")["installations"]
                self.assertEqual([(item["dir_name"], item["version"]) for item in found], [(NAME, VERSION)])
                removed = self.install(*flags, "--uninstall")
                self.assertEqual(removed["removed_from"], [str(target / NAME)])
                self.assertEqual(list(target.iterdir()), [])
        self.assertEqual(list(other.iterdir()), [])
        self.assertFalse(self.data.exists())
