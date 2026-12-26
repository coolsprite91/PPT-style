"""Small, synthetic decks and isolated homes. No installed skill is needed."""

import json
import os
import subprocess
import sys
import tempfile
import unittest
from io import BytesIO
from pathlib import Path
from unittest.mock import patch

from PIL import Image
from pptx import Presentation
from pptx.util import Inches, Pt

ROOT = Path(__file__).resolve().parents[1]
SCRIPTS = ROOT / "scripts"
# The standalone scripts import their siblings by module name.
sys.path.insert(0, str(SCRIPTS))


def make_deck(path, pages=1, *, body="圆形有 12 个", notes="", color=None,
              size=16, moved=0, table=False, speakers=()):
    """Build independently of the builder under test, with three movable boxes."""
    prs = Presentation()
    prs.slide_width = Inches(12)
    prs.slide_height = Inches(7)
    for i in range(pages):
        slide = prs.slides.add_slide(prs.slide_layouts[6])
        caption = "汇报人：" + speakers[i] if speakers else "蓝色与橙色分别标出两组图形，按行展示排列顺序。"
        for j, text in enumerate((f"图形练习 {i + 1}", body, caption)):
            x = Inches(1) + (Pt(6) if j < moved else 0)
            box = slide.shapes.add_textbox(x, Inches(j + 1), Inches(9), Inches(1))
            box.text = text
            run = box.text_frame.paragraphs[0].runs[0]
            run.font.size = Pt((24, size, 18)[j])
            run.font.name = "Arial"
        if notes:
            slide.notes_slide.notes_text_frame.text = notes
        if color:
            stream = BytesIO()
            Image.new("RGB", (8, 8), color).save(stream, "PNG")
            stream.seek(0)
            slide.shapes.add_picture(stream, Inches(1), Inches(5), Inches(1))
        if table:
            shape = slide.shapes.add_table(2, 2, Inches(3), Inches(5), Inches(3), Inches(1))
            shape.table.cell(0, 0).text = "图案"
    prs.save(str(path))
    return path


class Sandbox(unittest.TestCase):
    def setUp(self):
        folder = tempfile.TemporaryDirectory()
        self.addCleanup(folder.cleanup)
        self.root = Path(folder.name).resolve()
        self.home = self.root / "home"
        self.home.mkdir()
        self.data = self.home / ".ppt-style"
        env = patch.dict(os.environ, HOME=str(self.home), USERPROFILE=str(self.home),
                         PPT_STYLE_HOME=str(self.data), PYTHONDONTWRITEBYTECODE="1")
        env.start()
        for key in ("OneDrive", "OneDriveCommercial", "OneDriveConsumer"):
            os.environ.pop(key, None)
        self.addCleanup(env.stop)

    def cli(self, script, *args, code=0):
        result = subprocess.run(
            [sys.executable, "-B", "-X", "utf8", str(SCRIPTS / script), *map(str, args)],
            cwd=self.root, capture_output=True, encoding="utf-8", timeout=30,
        )
        self.assertEqual(result.returncode, code, result.stderr or result.stdout)
        return json.loads(result.stdout)
