"""Exercise retrieval without private files or a network connection."""
import unittest
from unittest.mock import patch
from pathlib import Path
from tempfile import TemporaryDirectory

from local_materials import lookup, search


def deck(name, *texts):
    return {"path": name, "ext": ".pptx",
            "slides": [{"sample": t, "pictures": n, "timing": n > 1, "transition": False}
                       for n, t in enumerate(texts)]}


class MaterialTests(unittest.TestCase):
    def test_specific_topic_precedes_direction_hint(self):
        docs = [deck("发展历程.pptx", "答辩"), deck("职业生涯规划.pptx", "封面", "实践")]
        hits = search(docs, ["电子信息工程大学生职业生涯规划大赛"], "04")
        self.assertEqual(hits[0]["path"], "职业生涯规划.pptx")
        self.assertIn("职业生涯规划", hits[0]["matched_terms"])
        self.assertEqual(hits[1]["matched_terms"], [])

    def test_preserve_slide_numbers_and_skip_instructions(self):
        items = [deck("课堂互动.pptx", "增加图片视频教程", "动效时长修改方法", "互动", "总结")]
        hit = search(items, ["感恩班会"], "05")[0]
        self.assertEqual(hit["matched_terms"], [])
        self.assertEqual(hit["inspect_pages"], [3, 4])
        self.assertTrue(hit["page_features"][0]["timing"])
        self.assertEqual(search([deck("课堂.pptx", "视频教程")], [], "05"), [])

    def test_missing_library_and_font_only_search(self):
        with TemporaryDirectory() as tmp:
            folder = Path(tmp) / "library"
            with patch.dict("os.environ", {"PPT_MATERIALS_DIR": str(folder)}):
                self.assertEqual(lookup(["行楷"])["status"], "unavailable")
                folder.mkdir()
                font = folder / "行楷.ttf"
                font.touch()
                self.assertEqual(lookup(["行楷"])["status"], "no_match")
                self.assertEqual(lookup(["行楷"], kind="ttf")["candidates"][0]["file_path"], str(font.resolve()))
                self.assertEqual(list(folder.iterdir()), [font])
