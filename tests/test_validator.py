import importlib.util
import json
import tempfile
import unittest
from pathlib import Path
from unittest.mock import Mock

from validator.config import load_config
from validator.criteria import canonical_criterion, normalize_severity
from validator.llm import BaseProvider, LLMCache, LLMError, cache_key, chat_json, extract_json
from validator.models import (
    Conclusion,
    ReportData,
    Requirement,
    RequirementCheck,
    RunPassport,
    SetCheck,
    SetIssue,
    Stats,
    Violation,
)
from validator.report.markdown import render_markdown, write_markdown


class ExtractJsonTests(unittest.TestCase):
    def test_plain_json(self):
        self.assertEqual(extract_json('{"items": [1]}'), {"items": [1]})

    def test_fenced_json(self):
        fence = chr(96) * 3
        self.assertEqual(extract_json(f'{fence}json\n[1, 2]\n{fence}'), [1, 2])

    def test_json_with_surrounding_text(self):
        self.assertEqual(extract_json('Ответ: {"ready": true}\nКонец.'), {"ready": True})

    def test_invalid_json(self):
        with self.assertRaises(LLMError):
            extract_json('Ответ: {"ready": nope}')


class CriteriaTests(unittest.TestCase):
    def test_canonical_criterion(self):
        cases = [
            (" неоднозначность ", "individual", "Однозначность (Unambiguous)"),
            ("полнота", "set", "Полнота набора (Complete)"),
            ("Произвольный критерий", "individual", "Произвольный критерий"),
        ]
        for raw, scope, expected in cases:
            with self.subTest(raw=raw, scope=scope):
                self.assertEqual(canonical_criterion(raw, prefer=scope), expected)

    def test_normalize_severity(self):
        cases = {
            "критично": ["критический", " CRITICAL ", "**High severity**"],
            "существенно": ["существенный", "medium", "средняя серьёзность"],
            "замечание": ["minor", "низкая", "несущественное", "", "unknown"],
        }
        for expected, variants in cases.items():
            for raw in variants:
                with self.subTest(raw=raw):
                    self.assertEqual(normalize_severity(raw), expected)


class CacheTests(unittest.TestCase):
    def test_key_changes_with_request(self):
        provider = BaseProvider("model", 0.1)
        expected = cache_key(provider, "system", "user")
        self.assertRegex(expected, r"^[0-9a-f]{64}$")
        self.assertEqual(cache_key(BaseProvider("model", 0.1), "system", "user"), expected)
        for system, user in [("new system", "user"), ("system", "new user")]:
            with self.subTest(system=system, user=user):
                self.assertNotEqual(cache_key(provider, system, user), expected)
        for changed in [
            BaseProvider("other model", 0.1),
            BaseProvider("model", 0.2),
        ]:
            self.assertNotEqual(cache_key(changed, "system", "user"), expected)
        provider.name = "other provider"
        self.assertNotEqual(cache_key(provider, "system", "user"), expected)

    def test_changed_system_bypasses_old_response(self):
        with tempfile.TemporaryDirectory() as directory:
            provider = BaseProvider("model", 0.1)
            provider.chat = Mock(side_effect=['{"version": 1}', '{"version": 2}', '{"version": 3}'])
            legacy_path = Path(directory) / "stage1_extract.json"
            legacy_path.write_text(json.dumps({"version": 0}), encoding="utf-8")
            cache = LLMCache(directory)
            log = Mock()
            self.assertEqual(chat_json(provider, "old", "user", log, cache=cache), {"version": 1})
            self.assertEqual(chat_json(provider, "old", "user", log, cache=cache), {"version": 1})
            self.assertEqual(chat_json(provider, "new", "user", log, cache=cache), {"version": 2})
            self.assertEqual(chat_json(provider, "new", "user", log), {"version": 3})
            self.assertEqual(chat_json(provider, "new", "user", log, cache=cache), {"version": 2})
            self.assertEqual(provider.chat.call_count, 3)

    def test_no_cache_config(self):
        for provider in ("gemini", "openai", "zai"):
            with self.subTest(provider=provider):
                self.assertFalse(load_config(provider).no_cache)
                self.assertTrue(load_config(provider, no_cache=True).no_cache)


def make_report():
    requirement = Requirement("Т-01", "A|B", "Раздел", "Текст", "Первая\r\nвторая", "данных")
    violation = Violation("Полнота", "Стандарт", "замечание", "", "Описание дефекта", "Уточнить")
    issue = SetIssue("Полнота набора", "Стандарт", "существенно",
                     description="Описание набора", recommendation="Дополнить")
    return ReportData(
        passport=RunPassport("Документ", "input.md", "2026-01-01", "fake", "test", "1", "abc"),
        requirements=[requirement],
        checks=[RequirementCheck(requirement, "выявлены дефекты", "", [violation])],
        set_check=SetCheck([issue]),
        stats=Stats(total=1),
        conclusion=Conclusion(),
    )


class MarkdownTests(unittest.TestCase):
    def test_render_escapes_table_cells_and_separates_paragraphs(self):
        markdown = render_markdown(make_report())
        self.assertIn(r"A\|B", markdown)
        self.assertIn("Первая вторая", markdown)
        self.assertNotIn("\r", markdown)
        self.assertIn("Описание: Описание дефекта\n\nРекомендация: Уточнить", markdown)
        self.assertIn("Описание: Описание набора\n\nРекомендация: Дополнить", markdown)

    def test_write_creates_parent_directory(self):
        report = make_report()
        with tempfile.TemporaryDirectory() as directory:
            path = Path(directory) / "nested" / "output" / "report.md"
            write_markdown(report, path)
            self.assertEqual(path.read_text(encoding="utf-8"), render_markdown(report))


@unittest.skipUnless(importlib.util.find_spec("docx"), "python-docx не установлен")
class DocxTests(unittest.TestCase):
    def test_render_a4_heading_style_and_empty_verdict(self):
        from docx.oxml.ns import qn
        from docx.shared import Cm

        from validator.report.docx_out import render_docx

        report = make_report()
        report.checks[0].verdict = ""
        document = render_docx(report)
        section = document.sections[0]
        self.assertEqual(section.page_width.twips, Cm(21.0).twips)
        self.assertEqual(section.page_height.twips, Cm(29.7).twips)
        headings = [paragraph for paragraph in document.paragraphs
                    if paragraph.style.name.startswith("Heading")]
        self.assertTrue(headings)
        self.assertIn("6. Итог", [paragraph.text for paragraph in headings])
        for paragraph in headings:
            with self.subTest(heading=paragraph.text):
                self.assertEqual(paragraph._p.pPr[0].tag, qn("w:pStyle"))

    def test_write_clean_verdict_has_no_critical_color(self):
        from docx import Document

        from validator.report.docx_out import COLOR_CRITICAL, write_docx

        report = make_report()
        report.checks[0].verdict = "дефектов не выявлено"
        report.checks[0].violations.clear()
        with tempfile.TemporaryDirectory() as directory:
            path = Path(directory) / "nested" / "report.docx"
            write_docx(report, path)
            document = Document(path)
        verdict = next(p for p in document.paragraphs if p.text.startswith("Вердикт: "))
        verdict_run = next(run for run in verdict.runs if run.text == "дефектов не выявлено")
        self.assertNotEqual(verdict_run.font.color.rgb, COLOR_CRITICAL)
