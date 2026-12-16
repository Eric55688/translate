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

    def test_direct_word(self):
        with tempfile.TemporaryDirectory() as tmp:
            root = Path(tmp)
            src = root/"Word 論文.DOCX"
            d = paper.Document()
            p = d.add_paragraph("Feed ")
            p.add_run("rate").bold = True
            d.add_table(rows=1, cols=1).cell(0, 0).text = "Time 15"
            d.sections[0].header.paragraphs[0].text = "Title"
            pix = paper.pdf.Pixmap(paper.pdf.csRGB, paper.pdf.IRect(0, 0, 100, 40), False)
            pix.clear_with(255)
            d.add_picture(io.BytesIO(pix.tobytes("png")))
            d.save(src)
            original = src.read_bytes()

            def reply(req, timeout):
                msg = json.loads(req.data)["messages"][0]
                if msg.get("images"):
                    values = ["Speed → 速度"]
                else:
                    mapping = {"[[R1]]Feed [[/R1]][[R2]]rate[[/R2]]": "[[R1]]進給[[/R1]][[R2]]率[[/R2]]", "Time 15": "時間 15", "Title": "標題"}
                    values = [mapping[k] for k in json.loads(msg["content"].splitlines()[-1])]
                data = {"blocks": [{"text": v} for v in values]}
                return io.BytesIO(json.dumps({"done": True, "message": {"content": json.dumps(data)}}).encode())

            args = ["paper.py", str(src), "--out", tmp, "--local", "--word-only"]
            with patch.object(sys, "argv", args), patch.object(paper.request, "build_opener") as build, patch.object(
                    paper, "convert_office", side_effect=AssertionError("unnecessary conversion")):
                build.return_value.open.side_effect = reply
                paper.main()
                paper.main()
                self.assertEqual(build.return_value.open.call_count, 2)
            out = paper.Document(next(root.glob("*/*.docx")))
            self.assertEqual(src.read_bytes(), original)
            self.assertEqual(out.paragraphs[0].text, "進給率")
            self.assertEqual(out.tables[0].cell(0, 0).text, "時間 15")
            self.assertEqual(out.sections[0].header.paragraphs[0].text, "標題")
            self.assertEqual(len(out.inline_shapes), 1)
            self.assertIn("速度", out.paragraphs[-1].text)

    def test_style_and_footnote_roundtrip(self):
        doc = paper.Document()
        p = doc.add_paragraph()
        p.add_run("Abstract: ").bold = True
        p.add_run("Area m")
        p.add_run("2").font.superscript = True
        p.add_run(" and H")
        p.add_run("2").font.subscript = True
        p.add_run("O")
        p.add_run("[1]").font.superscript = True
        ref = paper.OxmlElement("w:footnoteReference")
        ref.set(paper.qn("w:id"), "1")
        p.add_run()._r.append(ref)
        p.add_run("After")
        first, last = list(paper.word_groups(doc.element.body))
        result = paper.marked_text(first).replace("Abstract:", "摘要：").replace("Area", "面積").replace("and", "與")
        self.assertFalse(paper.write_parts(first, result)[1])
        paper.write_parts(last, "後文")
        buf = io.BytesIO()
        doc.save(buf)
        runs = paper.Document(buf).paragraphs[0].runs
        self.assertTrue(runs[0].bold)
        self.assertIsNone(runs[1].bold)
        self.assertEqual(runs[1].text, "面積 m")
        self.assertTrue(runs[2].font.superscript)
        self.assertTrue(runs[4].font.subscript)
        self.assertTrue(runs[6].font.superscript)
        self.assertIn("footnoteReference", runs[-2]._r.xml)
        self.assertEqual(runs[-1].text, "後文")

    def test_marker_loss_report(self):
        with tempfile.TemporaryDirectory() as tmp:
            root = Path(tmp)
            src = root/"input.docx"
            d = paper.Document()
            p = d.add_paragraph()
            p.add_run("Abstract: ").bold = True
            p.add_run("Text")
            d.save(src)
            with patch.object(sys, "argv", ["paper.py", str(src), "--local", "--word-only", "--out", tmp]), patch.object(
                    paper, "local_translate", return_value={"blocks": [{"text": "[[R1]]摘要：內容"}]}):
                paper.main()
            word = next(root.glob("*/*.docx"))
            self.assertEqual(paper.Document(word).paragraphs[0].text, "摘要：內容")
            qa = json.loads(word.with_suffix(".qa.json").read_text("utf-8"))
            self.assertTrue(qa[0]["format_fallback"])

    def test_latex_and_cache(self):
        raw = r'{"blocks":[{"text":"\frac{1}{2} \alpha \beta \times \theta \nu \right \\frac\nA\u4e2d"}]}'
        expected = r"\frac{1}{2} \alpha \beta \times \theta \nu \right \frac" + "\nA中"
        with tempfile.TemporaryDirectory() as tmp:
            cache = Path(tmp)/"text_0001.json"
            cache.write_text(raw, encoding="utf-8")
            self.assertEqual(paper.read_cache(cache, False)["blocks"][0]["text"], expected)
            self.assertEqual(json.loads(cache.read_text("utf-8"))["blocks"][0]["text"], expected)
            self.assertEqual(paper.read_cache(cache, True)["blocks"][0]["text"], expected)
            bad = {"blocks": [{"table": [["\x00"]]}]}
            with self.assertRaises(ValueError):
                paper.save_cache(cache, bad)
            cache.write_text(json.dumps(bad), encoding="utf-8")
            with self.assertRaises(ValueError):
                paper.read_cache(cache, True)
            self.assertIsNone(paper.read_cache(cache, False))
            self.assertTrue(cache.with_suffix(".invalid.json").exists())

    def test_retry_control_char(self):
        def response(text):
            content = json.dumps({"blocks": [{"text": text}]})
            return io.BytesIO(json.dumps({"done": True, "message": {"content": content},
                                          "choices": [{"message": {"content": content}}]}).encode())
        with patch.object(paper.request, "build_opener") as build:
            build.return_value.open.side_effect = [response("\x01"), response("成功")]
            self.assertEqual(paper.local_translate("", None, "model")["blocks"][0]["text"], "成功")
        with patch.object(paper.request, "urlopen", side_effect=[response("\x00"), response("成功")]), patch.object(paper.time, "sleep"):
            self.assertEqual(paper.translate("", b"img", "model", "https://example.org")["blocks"][0]["text"], "成功")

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
