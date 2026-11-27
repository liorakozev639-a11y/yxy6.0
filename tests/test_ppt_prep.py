import importlib.util
import json
import subprocess
import sys
import tempfile
import unittest
import zipfile
from datetime import date
from pathlib import Path


MODULE = Path(__file__).resolve().parents[1] / "skills" / "ppt-exam-prep" / "scripts" / "ppt_prep.py"
spec = importlib.util.spec_from_file_location("ppt_prep", MODULE)
ppt_prep = importlib.util.module_from_spec(spec)
spec.loader.exec_module(ppt_prep)


class PrepTests(unittest.TestCase):
    def setUp(self):
        self.tmp = tempfile.TemporaryDirectory()
        self.addCleanup(self.tmp.cleanup)
        self.root = Path(self.tmp.name)

    def make_pptx(self, reversed_order=False):
        path = self.root / "sample.pptx"
        slide1 = '''<?xml version="1.0" encoding="UTF-8"?>
        <p:sld xmlns:p="http://schemas.openxmlformats.org/presentationml/2006/main"
               xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main">
          <p:cSld><p:spTree><p:sp><p:txBody><a:p><a:r><a:t>第一章 概念</a:t></a:r></a:p><a:p><a:r><a:t>定义 A</a:t></a:r></a:p></p:txBody></p:sp>
          <p:pic/></p:spTree></p:cSld>
        </p:sld>'''
        slide2 = '''<?xml version="1.0" encoding="UTF-8"?>
        <p:sld xmlns:p="http://schemas.openxmlformats.org/presentationml/2006/main"
               xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main">
          <p:cSld><p:spTree><p:sp><p:txBody><a:p><a:r><a:t>定义 B</a:t></a:r></a:p></p:txBody></p:sp></p:spTree></p:cSld>
        </p:sld>'''
        order = ("rId2", "rId1") if reversed_order else ("rId1", "rId2")
        presentation = '''<?xml version="1.0" encoding="UTF-8"?>
        <p:presentation xmlns:p="http://schemas.openxmlformats.org/presentationml/2006/main"
          xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships">
          <p:sldIdLst><p:sldId id="256" r:id="%s"/><p:sldId id="257" r:id="%s"/></p:sldIdLst>
        </p:presentation>''' % order
        relationships = '''<?xml version="1.0" encoding="UTF-8"?>
        <Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">
          <Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/slide" Target="slides/slide1.xml"/>
          <Relationship Id="rId2" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/slide" Target="slides/slide2.xml"/>
        </Relationships>'''
        with zipfile.ZipFile(path, "w") as archive:
            archive.writestr("ppt/presentation.xml", presentation)
            archive.writestr("ppt/_rels/presentation.xml.rels", relationships)
            archive.writestr("ppt/slides/slide1.xml", slide1)
            archive.writestr("ppt/slides/slide2.xml", slide2)
        return path

    def test_extracts_text_and_flags_images(self):
        result = ppt_prep.extract_pptx(self.make_pptx())
        self.assertEqual([s["number"] for s in result["slides"]], [1, 2])
        self.assertEqual(result["slides"][0]["text"], "第一章 概念\n定义 A")
        self.assertIn("image", result["slides"][0]["flags"])
        self.assertEqual(result["slides"][1]["flags"], [])

    def test_uses_display_order_and_detects_changed_deck(self):
        path = self.make_pptx(reversed_order=True)
        result = ppt_prep.extract_pptx(path)
        self.assertEqual(result["slides"][0]["number"], 1)
        self.assertEqual(result["slides"][0]["text"], "定义 B")
        self.assertEqual(result["slides"][1]["text"], "第一章 概念\n定义 A")
        ppt_prep.assert_source_current(result)
        with zipfile.ZipFile(path, "a") as archive:
            archive.writestr("ppt/extra.txt", "changed")
        with self.assertRaisesRegex(ValueError, "changed"):
            ppt_prep.assert_source_current(result)

    def test_preview_skips_title_only_slide_without_exam_date(self):
        source = {"slides": [
            {"number": 1, "text": "课程标题", "flags": []},
            {"number": 2, "text": "需求弹性是需求量变化百分比与价格变化百分比的比值。", "flags": []},
        ]}
        self.assertEqual(ppt_prep.sample_slide(source)["number"], 2)

    def test_changed_deck_blocks_quiz_but_keeps_usage_summary_readable(self):
        pptx = self.make_pptx()
        sources = ppt_prep.extract_pptx(pptx)
        source_path = self.root / "sources.json"
        source_path.write_text(json.dumps(sources, ensure_ascii=False), encoding="utf-8")
        state_path = self.root / "state.json"
        ppt_prep.initialize_state(state_path, source_path, date(2026, 12, 10))
        with zipfile.ZipFile(pptx, "a") as archive:
            archive.writestr("ppt/extra.txt", "changed")
        with self.assertRaisesRegex(ValueError, "changed"):
            ppt_prep.select_due(state_path, date(2026, 12, 1), 3)
        self.assertEqual(ppt_prep.metrics(state_path)["points"], 0)

    def test_state_persists_and_due_changes_after_answer(self):
        sources = ppt_prep.extract_pptx(self.make_pptx())
        source_path = self.root / "sources.json"
        source_path.write_text(json.dumps(sources, ensure_ascii=False), encoding="utf-8")
        state_path = self.root / "state.json"
        ppt_prep.initialize_state(state_path, source_path, date(2026, 12, 10))
        ppt_prep.import_points(state_path, [{"id": "kp1", "title": "概念 A", "slides": [1]}])
        self.assertEqual(ppt_prep.select_due(state_path, date(2026, 12, 1), 3)[0]["id"], "kp1")
        ppt_prep.record_grade(state_path, "kp1", 2, date(2026, 12, 1))
        self.assertEqual(ppt_prep.select_due(state_path, date(2026, 12, 1), 3), [])
        saved = json.loads(state_path.read_text(encoding="utf-8"))
        self.assertEqual(saved["points"][0]["attempts"], 1)
        self.assertEqual(saved["points"][0]["next_due"], "2026-12-02")

    def test_rejects_invalid_slide_reference(self):
        sources = ppt_prep.extract_pptx(self.make_pptx())
        source_path = self.root / "sources.json"
        source_path.write_text(json.dumps(sources, ensure_ascii=False), encoding="utf-8")
        state_path = self.root / "state.json"
        ppt_prep.initialize_state(state_path, source_path, date(2026, 12, 10))
        with self.assertRaises(ValueError):
            ppt_prep.import_points(state_path, [{"id": "kp1", "title": "不存在", "slides": [9]}])

    def test_weak_summary_and_exam_date_update(self):
        sources = ppt_prep.extract_pptx(self.make_pptx())
        source_path = self.root / "sources.json"
        source_path.write_text(json.dumps(sources, ensure_ascii=False), encoding="utf-8")
        state_path = self.root / "state.json"
        ppt_prep.initialize_state(state_path, source_path, date(2026, 12, 10))
        ppt_prep.import_points(state_path, [{"id": "kp1", "title": "概念 A", "slides": [1]}])
        ppt_prep.record_grade(state_path, "kp1", 0, date(2026, 12, 1))
        self.assertEqual(ppt_prep.weak_points(state_path, 3)[0]["id"], "kp1")
        ppt_prep.set_exam_date(state_path, date(2026, 11, 30))
        saved = json.loads(state_path.read_text(encoding="utf-8"))
        self.assertEqual(saved["points"][0]["next_due"], "2026-11-30")

    def test_cli_runs_installable_workflow(self):
        pptx = self.make_pptx()
        source = self.root / "sources.json"
        state = self.root / "state.json"
        points = self.root / "points.json"
        points.write_text('[{"id":"kp1","title":"概念 A","slides":[1]}]', encoding="utf-8")

        def run(*args):
            result = subprocess.run([sys.executable, str(MODULE), *map(str, args)], capture_output=True, text=True, check=True, encoding="utf-8")
            return json.loads(result.stdout)

        self.assertEqual(run("extract", pptx, "--out", source)["slides"], 2)
        self.assertEqual(run("slides", source, "--limit", 1)["slides"][0]["number"], 1)
        self.assertEqual(run("slide", source, 1)["text"], "第一章 概念\n定义 A")
        self.assertEqual(run("sample", source)["number"], 1)
        run("init", state, "--source", source, "--exam", "2026-12-10")
        self.assertEqual(run("import-points", state, points)["added"], 1)
        question_path = self.root / "question.json"
        question_path.write_text(json.dumps({"point_id": "kp1", "slide": 1, "stem": "定义是什么？", "answer": "定义 A", "evidence": "定义 A"}, ensure_ascii=False), encoding="utf-8")
        self.assertEqual(run("save-question", state, question_path)["id"], "q1")
        self.assertEqual(run("issue", state, "--point", "kp1")["id"], "q1")
        self.assertEqual(run("reveal", state, "--id", "q1")["answer"], "定义 A")
        self.assertEqual(run("due", state, "--today", "2026-12-01")[0]["id"], "kp1")
        self.assertEqual(run("record", state, "--id", "kp1", "--grade", 2, "--today", "2026-12-01")["next_due"], "2026-12-02")
        self.assertTrue(run("flag-question", state, "--id", "q1")["flagged"])
        self.assertIsNone(run("issue", state, "--point", "kp1"))
        self.assertEqual(run("log-usage", state, "--operation", "quiz", "--input-tokens", 40, "--output-tokens", 20, "--elapsed-ms", 800)["usage_samples"], 1)

    def test_metrics_contains_counts_without_course_content(self):
        sources = ppt_prep.extract_pptx(self.make_pptx())
        source_path = self.root / "sources.json"
        source_path.write_text(json.dumps(sources, ensure_ascii=False), encoding="utf-8")
        state_path = self.root / "state.json"
        ppt_prep.initialize_state(state_path, source_path, date(2026, 12, 10))
        ppt_prep.import_points(state_path, [{"id": "kp1", "title": "概念 A", "slides": [1]}])
        ppt_prep.record_grade(state_path, "kp1", 0, date(2026, 12, 1))
        ppt_prep.record_grade(state_path, "kp1", 2, date(2026, 12, 2))
        metrics = ppt_prep.metrics(state_path)
        self.assertEqual(metrics["practice_days"], 2)
        self.assertEqual(metrics["attempts"], 2)
        self.assertEqual(metrics["correct"], 1)
        self.assertNotIn("概念 A", json.dumps(metrics, ensure_ascii=False))

    def test_question_requires_exact_source_evidence_and_can_be_reused(self):
        sources = ppt_prep.extract_pptx(self.make_pptx())
        source_path = self.root / "sources.json"
        source_path.write_text(json.dumps(sources, ensure_ascii=False), encoding="utf-8")
        state_path = self.root / "state.json"
        ppt_prep.initialize_state(state_path, source_path, date(2026, 12, 10))
        ppt_prep.import_points(state_path, [{"id": "kp1", "title": "概念 A", "slides": [1]}])
        question = {"point_id": "kp1", "slide": 1, "stem": "课件给出的定义是什么？", "answer": "定义 A", "evidence": "定义 A"}
        saved = ppt_prep.save_question(state_path, question)
        self.assertEqual(saved["id"], "q1")
        issued = ppt_prep.issue_question(state_path, "kp1")
        self.assertNotIn("answer", issued)
        self.assertEqual(issued["uses"], 1)
        self.assertEqual(ppt_prep.reveal_question(state_path, "q1")["answer"], "定义 A")
        self.assertEqual(ppt_prep.issue_question(state_path, "kp1")["uses"], 2)

    def test_question_rejects_unsupported_answer(self):
        sources = ppt_prep.extract_pptx(self.make_pptx())
        source_path = self.root / "sources.json"
        source_path.write_text(json.dumps(sources, ensure_ascii=False), encoding="utf-8")
        state_path = self.root / "state.json"
        ppt_prep.initialize_state(state_path, source_path, date(2026, 12, 10))
        ppt_prep.import_points(state_path, [{"id": "kp1", "title": "概念 A", "slides": [1]}])
        bad = {"point_id": "kp1", "slide": 1, "stem": "课件给出的定义是什么？", "answer": "编造答案", "evidence": "定义 A"}
        with self.assertRaises(ValueError):
            ppt_prep.save_question(state_path, bad)
        self.assertEqual(json.loads(state_path.read_text(encoding="utf-8"))["questions"], [])

    def test_usage_log_only_accepts_reported_token_counts(self):
        sources = ppt_prep.extract_pptx(self.make_pptx())
        source_path = self.root / "sources.json"
        source_path.write_text(json.dumps(sources, ensure_ascii=False), encoding="utf-8")
        state_path = self.root / "state.json"
        ppt_prep.initialize_state(state_path, source_path, date(2026, 12, 10))
        self.assertEqual(ppt_prep.metrics(state_path)["usage_samples"], 0)
        ppt_prep.record_usage(state_path, "quiz", 120, 35, 1800)
        summary = ppt_prep.metrics(state_path)
        self.assertEqual(summary["usage_samples"], 1)
        self.assertEqual(summary["input_tokens"], 120)
        self.assertEqual(summary["output_tokens"], 35)
        self.assertEqual(summary["elapsed_ms"], 1800)
        with self.assertRaises(ValueError):
            ppt_prep.record_usage(state_path, "quiz", -1, 35, 1800)


if __name__ == "__main__":
    unittest.main()
