import os
import tempfile
import unittest
from pathlib import Path
from unittest.mock import Mock, patch

from deep_translator import GoogleTranslator
from deep_translator.exceptions import NotValidLength, RequestError, TooManyRequests
from deep_translator.validate import is_input_valid
from docx import Document
from docx.shared import Pt

from main import (
    GOOGLE_MAX_BYTES,
    GOOGLE_MAX_CHARS,
    MAX_BYTES,
    MAX_CHARS,
    MIN_REQUEST_INTERVAL,
    FallbackTranslator,
    QuotaExceededError,
    RateLimitedTranslator,
    RateLimitError,
    SafeMyMemoryTranslator,
    build_translator_from_env,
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


class FakeClock:
    def __init__(self, start: float = 0.0) -> None:
        self.now = start
        self.sleeps: list[float] = []

    def monotonic(self) -> float:
        return self.now

    def sleep(self, seconds: float) -> None:
        self.sleeps.append(seconds)
        self.now += seconds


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
            count = translate_document(src, dst, translator, min_interval=0)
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
            clock = FakeClock()
            base_translator = ValidatingFakeTranslator()
            translator = RateLimitedTranslator(
                base_translator,
                sleep_fn=clock.sleep,
                monotonic_fn=clock.monotonic,
            )
            count = translate_document(project_docx, dst, translator)
            self.assertEqual(count, len(expected_non_empty))
            self.assertEqual(len(clock.sleeps), len(base_translator.calls) - 1)
            self.assertTrue(all(delay >= MIN_REQUEST_INTERVAL for delay in clock.sleeps))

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


class RateLimitedTranslatorTests(unittest.TestCase):
    def test_enforces_min_interval_and_caches_duplicates(self) -> None:
        clock = FakeClock()
        calls: list[str] = []

        class StubTranslator:
            def translate(self, text: str) -> str:
                calls.append(text)
                clock.now += 0.05
                return f"sw:{text}"

        wrapped = RateLimitedTranslator(
            StubTranslator(),
            min_interval=0.25,
            sleep_fn=clock.sleep,
            monotonic_fn=clock.monotonic,
        )
        results = wrapped.translate_batch(["one", "two", "one", "three"])
        self.assertEqual(results, ["sw:one", "sw:two", "sw:one", "sw:three"])
        self.assertEqual(calls, ["one", "two", "three"])
        self.assertEqual(clock.sleeps, [0.25, 0.25])

    def test_retries_too_many_requests_with_exponential_backoff(self) -> None:
        clock = FakeClock()
        attempts = 0

        class FlakyTranslator:
            def translate(self, text: str) -> str:
                nonlocal attempts
                attempts += 1
                if attempts == 1:
                    raise TooManyRequests()
                if attempts == 2:
                    raise RequestError()
                return "ok"

        wrapped = RateLimitedTranslator(
            FlakyTranslator(),
            min_interval=0.25,
            max_retries=3,
            retry_base_delay=2.0,
            max_retry_delay=5.0,
            sleep_fn=clock.sleep,
            monotonic_fn=clock.monotonic,
        )
        self.assertEqual(wrapped.translate("hello"), "ok")
        self.assertEqual(attempts, 3)
        self.assertEqual(clock.sleeps, [2.0, 4.0])

    def test_raises_after_max_retries_exhausted(self) -> None:
        clock = FakeClock()

        class AlwaysLimitedTranslator:
            def translate(self, text: str) -> str:
                raise TooManyRequests()

        wrapped = RateLimitedTranslator(
            AlwaysLimitedTranslator(),
            min_interval=0.25,
            max_retries=2,
            retry_base_delay=1.5,
            max_retry_delay=10.0,
            sleep_fn=clock.sleep,
            monotonic_fn=clock.monotonic,
        )
        with self.assertRaises(TooManyRequests):
            wrapped.translate("hello")
        self.assertEqual(clock.sleeps, [1.5, 3.0])

    def test_does_not_retry_non_transient_errors_or_cache_warnings(self) -> None:
        clock = FakeClock()
        calls = 0

        class NonTransientTranslator:
            def translate(self, text: str) -> str:
                nonlocal calls
                calls += 1
                if text == "bad":
                    raise NotValidLength(text, 0, 500)
                return "MYMEMORY WARNING: QUOTA"

        wrapped = RateLimitedTranslator(
            NonTransientTranslator(),
            min_interval=0.0,
            max_retries=3,
            sleep_fn=clock.sleep,
            monotonic_fn=clock.monotonic,
        )
        with self.assertRaises(NotValidLength):
            wrapped.translate("bad")
        self.assertEqual(calls, 1)
        self.assertEqual(clock.sleeps, [])

        self.assertEqual(wrapped.translate("warn"), "MYMEMORY WARNING: QUOTA")
        self.assertEqual(wrapped.translate("warn"), "MYMEMORY WARNING: QUOTA")
        self.assertEqual(calls, 3)

    def test_adaptive_slowdown_and_retry_after_header(self) -> None:
        clock = FakeClock()
        attempts = 0

        class RetryAfterTranslator:
            def translate(self, text: str) -> str:
                nonlocal attempts
                attempts += 1
                if attempts == 1:
                    raise RateLimitError("slow down", retry_after=7.0)
                return f"ok:{text}"

        wrapped = RateLimitedTranslator(
            RetryAfterTranslator(),
            min_interval=0.5,
            max_interval=4.0,
            max_retries=2,
            retry_base_delay=2.0,
            sleep_fn=clock.sleep,
            monotonic_fn=clock.monotonic,
        )
        self.assertEqual(wrapped.translate("first"), "ok:first")
        self.assertEqual(wrapped.translate("second"), "ok:second")
        self.assertEqual(wrapped.min_interval, 1.0)
        self.assertEqual(clock.sleeps, [7.0, 1.0])

    def test_does_not_retry_quota_exceeded_and_persists_disk_cache(self) -> None:
        with tempfile.TemporaryDirectory() as tmpdir:
            cache_file = Path(tmpdir) / ".translation_cache.json"
            clock = FakeClock()
            calls: list[str] = []

            class QuotaFailOnSecondTranslator:
                def translate(self, text: str) -> str:
                    calls.append(text)
                    if text == "second":
                        raise QuotaExceededError("Daily quota reached")
                    return f"sw:{text}"

            first_run = RateLimitedTranslator(
                QuotaFailOnSecondTranslator(),
                min_interval=0.0,
                max_retries=3,
                sleep_fn=clock.sleep,
                monotonic_fn=clock.monotonic,
                cache_path=cache_file,
                cache_namespace="en-US->sw-KE",
            )
            self.assertEqual(first_run.translate("first"), "sw:first")
            with self.assertRaises(QuotaExceededError):
                first_run.translate("second")
            self.assertEqual(calls, ["first", "second"])
            self.assertEqual(clock.sleeps, [])

            # Second run reloads "first" from disk without hitting the translator.
            second_calls: list[str] = []

            class RecoveryTranslator:
                def translate(self, text: str) -> str:
                    second_calls.append(text)
                    return f"sw:{text}"

            second_run = RateLimitedTranslator(
                RecoveryTranslator(),
                min_interval=0.0,
                sleep_fn=clock.sleep,
                monotonic_fn=clock.monotonic,
                cache_path=cache_file,
                cache_namespace="en-US->sw-KE",
            )
            self.assertEqual(second_run.translate("first"), "sw:first")
            self.assertEqual(second_run.translate("second"), "sw:second")
            self.assertEqual(second_calls, ["second"])


class SafeMyMemoryAndProviderTests(unittest.TestCase):
    def _mock_response(self, status_code: int, json_body: dict, headers: dict | None = None) -> Mock:
        resp = Mock()
        resp.status_code = status_code
        resp.headers = headers or {}
        resp.json.return_value = json_body
        resp.text = str(json_body)
        return resp

    def test_429_quota_vs_rate_limit_classification(self) -> None:
        session = Mock()
        translator = SafeMyMemoryTranslator(source="en-US", target="sw-KE", session=session)

        session.get.return_value = self._mock_response(
            429,
            {"responseData": {"translatedText": "MYMEMORY WARNING: YOU USED ALL AVAILABLE FREE TRANSLATIONS FOR TODAY"}},
        )
        with self.assertRaises(QuotaExceededError):
            translator.translate("hello")

        session.get.return_value = self._mock_response(
            429,
            {"responseDetails": "Too many requests"},
            headers={"Retry-After": "12"},
        )
        with self.assertRaises(RateLimitError) as ctx:
            translator.translate("hello")
        self.assertEqual(ctx.exception.retry_after, 12.0)

        session.get.return_value = self._mock_response(
            200,
            {"responseStatus": 429, "responseData": {"translatedText": "MYMEMORY WARNING: QUOTA"}},
        )
        with self.assertRaises(QuotaExceededError):
            translator.translate("hello")

    def test_build_translator_from_env_providers(self) -> None:
        with tempfile.TemporaryDirectory() as tmpdir:
            env_file = Path(tmpdir) / ".env"
            cache_file = Path(tmpdir) / "cache.json"

            env_file.write_text("MYMEMORY_EMAIL=user@example.com\n", encoding="utf-8")
            with patch.dict(os.environ, {}, clear=True):
                tr, max_c, max_b = build_translator_from_env(env_file, cache_file)
                self.assertIsInstance(tr.translator, SafeMyMemoryTranslator)
                self.assertEqual(tr.translator.email, "user@example.com")
                self.assertEqual((max_c, max_b), (MAX_CHARS, MAX_BYTES))

            env_file.write_text("TRANSLATOR_PROVIDER=google\n", encoding="utf-8")
            with patch.dict(os.environ, {}, clear=True):
                tr, max_c, max_b = build_translator_from_env(env_file, cache_file)
                self.assertIsInstance(tr.translator, GoogleTranslator)
                self.assertEqual((max_c, max_b), (GOOGLE_MAX_CHARS, GOOGLE_MAX_BYTES))

            env_file.write_text("\ufeffTRANSLATOR_PROVIDER=auto\n", encoding="utf-8")
            with patch.dict(os.environ, {}, clear=True):
                tr, max_c, max_b = build_translator_from_env(env_file, cache_file)
                self.assertIsInstance(tr, FallbackTranslator)
                self.assertEqual((max_c, max_b), (MAX_CHARS, MAX_BYTES))

            env_file.write_text("TRANSLATOR_PROVIDER=unknown\n", encoding="utf-8")
            with patch.dict(os.environ, {}, clear=True):
                with self.assertRaises(ValueError):
                    build_translator_from_env(env_file, cache_file)

    def test_fallback_translator_switches_permanently_on_quota_exceeded(self) -> None:
        primary_calls: list[str] = []
        fallback_calls: list[str] = []

        class Primary:
            def translate(self, text: str) -> str:
                primary_calls.append(text)
                if text == "two":
                    raise QuotaExceededError("Quota exhausted")
                return f"mm:{text}"

        class Fallback:
            def translate(self, text: str) -> str:
                fallback_calls.append(text)
                return f"gg:{text}"

        tr = FallbackTranslator(Primary(), Fallback)
        self.assertEqual(tr.translate("one"), "mm:one")
        self.assertEqual(tr.translate("two"), "gg:two")
        self.assertEqual(tr.translate("three"), "gg:three")
        self.assertEqual(primary_calls, ["one", "two"])
        self.assertEqual(fallback_calls, ["two", "three"])

    def test_fallback_errors_do_not_chain_quota_exceeded(self) -> None:
        class QuotaPrimary:
            def translate(self, text: str) -> str:
                raise QuotaExceededError("Quota exhausted")

        class FailingFallback:
            def translate(self, text: str) -> str:
                raise ConnectionError("RemoteDisconnected")

        tr = FallbackTranslator(QuotaPrimary(), FailingFallback)
        with self.assertRaises(ConnectionError) as ctx:
            tr.translate("hello")
        self.assertIsNone(ctx.exception.__context__)


if __name__ == "__main__":
    unittest.main()
