import io
import json
import sys
import tempfile
import unittest
from unittest.mock import patch
from pathlib import Path

import paper


class Pipeline(unittest.TestCase):
    def test_local_mode(self):
        with tempfile.TemporaryDirectory() as folder:
            src = Path(folder)/"local.pdf"
            with paper.pdf.open() as d:
                d.new_page().insert_text((40, 60), "Milling")
                d.save(src)
            def reply(req, timeout):
                self.assertEqual(req.full_url, "http://127.0.0.1:11434/api/chat")
                self.assertNotIn("Authorization", req.headers)
                body = json.loads(req.data)
                self.assertEqual(body["model"], "qwen3-vl:8b")
                self.assertTrue(body["messages"][0]["images"][0])
                msg = {"content": json.dumps({"blocks": [{"text": "銑削"}]})}
                return io.BytesIO(json.dumps({"done": True, "message": msg}).encode())
            args = ["paper.py", str(src), "--out", folder, "--word-only"]
            with patch.dict(paper.os.environ, PAPER_API_KEY="", PAPER_BASE_URL=""), patch.object(
                    paper.request, "build_opener") as build, patch.object(sys, "argv", args):
                build.return_value.open.side_effect = reply
                paper.main()
                with patch.dict(paper.os.environ, PAPER_API_KEY="dummy", PAPER_BASE_URL="https://example.org"):
                    with patch.object(sys, "argv", args + ["--local", "--out", str(Path(folder)/"forced")]):
                        paper.main()
                self.assertEqual(build.return_value.open.call_count, 2)
            word = next(Path(folder).glob("*/*.docx"))
            self.assertEqual(paper.Document(word).paragraphs[-1].text, "銑削")

    def test_bad_data(self):
        for b in [{"text": ""}, {"figure": [5, 0, 3, 10], "caption": "", "labels": []},
                  {"table": [["a", "b"], ["c"]]}]:
            with self.assertRaises(ValueError):
                paper.checked({"blocks": [b]})

    def test_resume(self):
        with tempfile.TemporaryDirectory() as folder:
            root = Path(folder)
            src = root/"sample.pdf"
            with paper.pdf.open() as d:
                for _ in range(2):
                    d.new_page().insert_text((40, 60), "Feed rate 300")
                d.save(src)
            blocks = [{"text": "進給率"}, {"table": [["單位"], ["mm/min"]]},
                      {"figure": [0, 0, 800, 200], "caption": "圖例",
                       "labels": [["Feed rate", "進給率"]]}]
            def reply(req, timeout):
                content = json.loads(req.data)["messages"][0]["content"]
                self.assertTrue(content[1]["image_url"]["url"].startswith("data:image/jpeg"))
                msg = {"content": json.dumps({"blocks": blocks})}
                return io.BytesIO(json.dumps({"choices": [{"message": msg}]}).encode())

            args = ["paper.py", str(src), "--out", folder, "--word-only"]
            with patch.dict(paper.os.environ, PAPER_API_KEY="dummy",
                            PAPER_BASE_URL="https://example.org/v1"), patch.object(sys, "argv", args):
                with patch.object(paper.request, "urlopen", side_effect=[reply_stub(), TimeoutError(), TimeoutError(), TimeoutError()]), patch.object(paper.time, "sleep"):
                    with self.assertRaises(TimeoutError):
                        paper.main()
                with patch.object(paper.request, "urlopen", side_effect=reply) as api:
                    paper.main()
                    paper.main()
                    self.assertEqual(api.call_count, 1)
            word = next(root.glob("*/*.docx"))
            doc = paper.Document(word)
            self.assertEqual(len(doc.tables), 2)
            self.assertEqual(len(doc.inline_shapes), 1)
            self.assertIn("300", json.loads(word.with_suffix(".qa.json").read_text("utf-8"))[1]["numbers_to_check"])


def reply_stub():
    msg = {"content": json.dumps({"blocks": [{"heading": "測試"}]})}
    return io.BytesIO(json.dumps({"choices": [{"message": msg}]}).encode())


if __name__ == "__main__":
    unittest.main()
