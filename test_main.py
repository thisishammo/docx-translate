import os
import tempfile
import unittest
from pathlib import Path
from unittest.mock import patch

from deep_translator.validate import is_input_valid
from docx import Document
from docx.shared import Pt

from main import (
    MAX_BYTES,
    MAX_CHARS,
    get_mymemory_email,
    load_dotenv,
    set_paragraph_text,
    split_text,
    translate_document,
    translate_text,
)

FAILING_PARAGRAPH = (
    "Our neighborhood was small, for it consisted only of your mother. She may "
    "probably have already told you that being left by her parents in indigent "
    "Circumstances she had retired into Wales on economical motives. There it "
    "was our friendship first commenced. Isobel was then one and twenty. "
    "Though’ pleasing both in her Person and Manners (between ourselves) she "
    "never possessed the hundreds part of my Beauty or Accomplishments. Isabel "
    "had seen the World. She had passed 2 Years at one of the first "
    "Boarding-schools in London; had spent a fortnight in Southampton."
)


class ValidatingFakeTranslator:
    """Enforces deep_translator's MyMemory limit and MyMemory's 500-byte API limit."""

    def __init__(self) -> None:
        self.calls: list[str] = []

    def translate(self, text: str) -> str:
        is_input_valid(text, max_chars=500)
        utf8_bytes = len(text.encode("utf-8"))
        if utf8_bytes > 500:
            raise AssertionError(f"Chunk exceeded 500 UTF-8 bytes: {utf8_bytes}")
        self.calls.append(text)
        return f"[sw]{text}"


class SplitAndTranslateTests(unittest.TestCase):
    def test_splits_failing_paragraph_under_limits(self) -> None:
        chunks = split_text(FAILING_PARAGRAPH)
        self.assertGreater(len(chunks), 1)
        for chunk in chunks:
            self.assertLessEqual(len(chunk), MAX_CHARS)
            self.assertLessEqual(len(chunk.encode("utf-8")), MAX_BYTES)
            self.assertTrue(is_input_valid(chunk, max_chars=500))
        self.assertEqual(" ".join(chunks), FAILING_PARAGRAPH)

    def test_boundary_499_and_500_chars(self) -> None:
        text_499 = "a" * 499
        text_500 = "a" * 250 + " " + "b" * 249
        self.assertEqual(split_text(text_499), [text_499])
        chunks_500 = split_text(text_500)
        self.assertEqual(chunks_500, ["a" * 250, "b" * 249])

    def test_multibyte_utf8_respects_byte_limit(self) -> None:
        # 4-byte emoji repeated 200 times: 200 chars (< 500), 800 bytes (> 500)
        emojis = "😀" * 200
        chunks = split_text(emojis)
        self.assertGreater(len(chunks), 1)
        for chunk in chunks:
            self.assertLessEqual(len(chunk), MAX_CHARS)
            self.assertLessEqual(len(chunk.encode("utf-8")), MAX_BYTES)
        self.assertEqual("".join(chunks), emojis)

    def test_clause_and_unbroken_token_fallbacks(self) -> None:
        long_sentence = (
            "First clause with details, "
            + "middle clause with many words, " * 20
            + "final clause."
        )
        chunks = split_text(long_sentence)
        self.assertGreater(len(chunks), 1)
        for chunk in chunks:
            self.assertTrue(is_input_valid(chunk, max_chars=500))

        unbroken = "x" * 1050
        token_chunks = split_text(unbroken)
        self.assertEqual([len(c) for c in token_chunks], [499, 499, 52])

    def test_translate_text_with_validating_fake(self) -> None:
        translator = ValidatingFakeTranslator()
        result = translate_text(translator, FAILING_PARAGRAPH)
        self.assertGreater(len(translator.calls), 1)
        self.assertTrue(result.startswith("[sw]Our neighborhood"))
        self.assertIn("[sw]She had passed 2 Years", result)

    def test_translate_text_rejects_mymemory_warning(self) -> None:
        class WarningTranslator:
            def translate(self, text: str) -> str:
                return "MYMEMORY WARNING: YOU USED ALL AVAILABLE FREE TRANSLATIONS FOR TODAY"

        with self.assertRaises(RuntimeError):
            translate_text(WarningTranslator(), "Hello world")

    def test_empty_and_whitespace_inputs(self) -> None:
        translator = ValidatingFakeTranslator()
        self.assertEqual(split_text("   "), [])
        self.assertEqual(translate_text(translator, ""), "")
        self.assertEqual(translate_text(translator, "   "), "   ")
        self.assertEqual(translator.calls, [])

    def test_invalid_limits_raise_value_error(self) -> None:
        with self.assertRaises(ValueError):
            split_text("abc", max_chars=0)
        with self.assertRaises(ValueError):
            split_text("abc", max_bytes=3)


class DocxTranslationTests(unittest.TestCase):
    def test_translates_in_place_and_preserves_empty_and_formatting(self) -> None:
        with tempfile.TemporaryDirectory() as tmpdir:
            src = Path(tmpdir) / "in.docx"
            dst = Path(tmpdir) / "out.docx"

            doc = Document()
            doc.add_paragraph("")
            p1 = doc.add_paragraph()
            r1 = p1.add_run("First ")
            r1.font.size = Pt(18)
            p1.add_run("paragraph.")
            doc.add_paragraph("")
            doc.add_paragraph(FAILING_PARAGRAPH)
            table = doc.add_table(rows=1, cols=1)
            table.cell(0, 0).text = "Cell text"
            doc.save(str(src))

            translator = ValidatingFakeTranslator()
            count = translate_document(src, dst, translator)
            self.assertEqual(count, 3)

            out = Document(str(dst))
            self.assertEqual(out.paragraphs[0].text, "")
            self.assertEqual(out.paragraphs[1].text, "[sw]First paragraph.")
            self.assertEqual(out.paragraphs[1].runs[0].font.size, Pt(18))
            self.assertEqual(out.paragraphs[2].text, "")
            self.assertIn("[sw]Our neighborhood", out.paragraphs[3].text)
            self.assertEqual(out.tables[0].cell(0, 0).text, "[sw]Cell text")

    def test_set_paragraph_text_keeps_non_text_runs(self) -> None:
        doc = Document()
        para = doc.add_paragraph()
        non_text_run = para.add_run("")
        non_text_run.italic = True
        para.add_run(" ")
        styled_run = para.add_run("Hello")
        styled_run.font.size = Pt(16)
        para.add_run(" world")

        set_paragraph_text(para, "Habari dunia")
        self.assertEqual(para.text, "Habari dunia")
        self.assertEqual(len(para.runs), 4)
        self.assertTrue(para.runs[0].italic)
        self.assertEqual(para.runs[2].text, "Habari dunia")
        self.assertEqual(para.runs[2].font.size, Pt(16))
        self.assertEqual(para.runs[3].text, "")

    def test_project_docx_dry_run_all_paragraphs(self) -> None:
        project_docx = Path("Project.pdf1.docx")
        if not project_docx.exists():
            self.skipTest("Project.pdf1.docx not present")

        src_doc = Document(str(project_docx))
        expected_non_empty = [i for i, p in enumerate(src_doc.paragraphs) if p.text.strip()]
        expected_drawings = [
            i
            for i, p in enumerate(src_doc.paragraphs)
            if "AlternateContent" in p._p.xml
        ]

        with tempfile.TemporaryDirectory() as tmpdir:
            dst = Path(tmpdir) / "translated.docx"
            translator = ValidatingFakeTranslator()
            count = translate_document(project_docx, dst, translator)
            self.assertEqual(count, len(expected_non_empty))

            out_doc = Document(str(dst))
            self.assertEqual(len(out_doc.paragraphs), len(src_doc.paragraphs))
            for idx, para in enumerate(out_doc.paragraphs):
                if idx in expected_non_empty:
                    self.assertTrue(para.text.startswith("[sw]"))
                else:
                    self.assertEqual(para.text, "")
            out_drawings = [
                i
                for i, p in enumerate(out_doc.paragraphs)
                if "AlternateContent" in p._p.xml
            ]
            self.assertEqual(out_drawings, expected_drawings)


class EnvConfigTests(unittest.TestCase):
    def test_loads_email_from_dotenv_formats(self) -> None:
        cases = [
            ("MYMEMORY_EMAIL=user@example.com\n", "user@example.com"),
            ('MYMEMORY_EMAIL="user@example.com"\n', "user@example.com"),
            ("MYMEMORY_EMAIL='user@example.com'\n", "user@example.com"),
            ("export MYMEMORY_EMAIL=user@example.com # inline comment\n", "user@example.com"),
            ('MYMEMORY_EMAIL="user#1@example.com" # comment\n', "user#1@example.com"),
            ("# comment\n\nMYMEMORY_EMAIL=   \n", None),
        ]
        for content, expected in cases:
            with self.subTest(content=content):
                with tempfile.TemporaryDirectory() as tmpdir:
                    env_file = Path(tmpdir) / ".env"
                    env_file.write_text(content, encoding="utf-8")
                    with patch.dict(os.environ, {}, clear=True):
                        self.assertEqual(get_mymemory_email(env_file), expected)

    def test_existing_env_var_takes_precedence_and_missing_file_is_ok(self) -> None:
        with tempfile.TemporaryDirectory() as tmpdir:
            missing_env = Path(tmpdir) / ".env"
            with patch.dict(os.environ, {}, clear=True):
                self.assertEqual(load_dotenv(missing_env), {})
                self.assertIsNone(get_mymemory_email(missing_env))

            env_file = Path(tmpdir) / ".env"
            env_file.write_text("MYMEMORY_EMAIL=from_file@example.com\n", encoding="utf-8")
            with patch.dict(os.environ, {"MYMEMORY_EMAIL": "from_shell@example.com"}, clear=True):
                self.assertEqual(get_mymemory_email(env_file), "from_shell@example.com")

    def test_env_example_contains_mymemory_email(self) -> None:
        env_example = Path(__file__).resolve().parent / ".env.example"
        self.assertTrue(env_example.is_file())
        parsed = {}
        with patch.dict(os.environ, {}, clear=True):
            parsed = load_dotenv(env_example)
        self.assertIn("MYMEMORY_EMAIL", parsed)
        self.assertTrue(parsed["MYMEMORY_EMAIL"])


if __name__ == "__main__":
    unittest.main()
