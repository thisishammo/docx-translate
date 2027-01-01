import json
import os
import re
import time
from pathlib import Path
from typing import Callable, List, Optional, Protocol, Union

import requests
from deep_translator import GoogleTranslator, MyMemoryTranslator
from deep_translator.exceptions import RequestError, TooManyRequests, TranslationNotFound
from deep_translator.validate import is_empty, is_input_valid, request_failed
from docx import Document
from docx.text.paragraph import Paragraph

MAX_CHARS = 499
MAX_BYTES = 499
GOOGLE_MAX_CHARS = 1800
GOOGLE_MAX_BYTES = 10000
MIN_REQUEST_INTERVAL = 1.0  # Gentle pacing (<= 1 req/sec) to avoid 429 bursts
MAX_ADAPTIVE_INTERVAL = 5.0
MAX_RETRIES = 5
RETRY_BASE_DELAY = 2.0
MAX_RETRY_DELAY = 60.0
SOURCE_DOCX = Path("Project.pdf1.docx")
OUTPUT_DOCX = Path("translated.docx")
DEFAULT_ENV_PATH = Path(__file__).resolve().parent / ".env"
DEFAULT_CACHE_PATH = Path(__file__).resolve().parent / ".translation_cache.json"

_SENTENCE_BREAK = re.compile(r'([.!?…]+["”’\')\]]*)\s+')
_CLAUSE_BREAK = re.compile(r'([,;:\u2014]+["”’\')\]]*)\s+')


class TranslatorProtocol(Protocol):
    def translate(self, text: str) -> str: ...


class RateLimitError(TooManyRequests):
    """HTTP 429 rate-limit error carrying an optional Retry-After delay."""

    def __init__(self, message: Optional[str] = None, retry_after: Optional[float] = None) -> None:
        super().__init__(message) if message else super().__init__()
        self.retry_after = retry_after


class QuotaExceededError(RuntimeError):
    """Non-retryable error raised when the translation provider's daily quota is exhausted."""


def _parse_retry_after(header_value: Optional[str]) -> Optional[float]:
    if not header_value:
        return None
    try:
        seconds = float(header_value.strip())
    except ValueError:
        return None
    return seconds if seconds > 0 else None


def _extract_mymemory_429_detail(response: requests.Response) -> str:
    try:
        payload = response.json()
    except ValueError:
        return response.text.strip()
    if isinstance(payload, dict):
        translated = (payload.get("responseData") or {}).get("translatedText")
        details = payload.get("responseDetails")
        return str(translated or details or response.text).strip()
    return response.text.strip()


def _is_mymemory_quota_message(text: str) -> bool:
    upper = text.upper()
    return (
        "MYMEMORY WARNING:" in upper
        or "USED ALL AVAILABLE FREE TRANSLATIONS" in upper
    )


class SafeMyMemoryTranslator(MyMemoryTranslator):
    """MyMemoryTranslator subclass that inspects 429 responses and reuses an HTTP session."""

    def __init__(
        self,
        source: str = "auto",
        target: str = "en",
        proxies: Optional[dict] = None,
        session: Optional[requests.Session] = None,
        timeout: float = 30.0,
        **kwargs,
    ) -> None:
        super().__init__(source=source, target=target, proxies=proxies, **kwargs)
        self._session = session or requests.Session()
        self._timeout = timeout

    def translate(
        self, text: str, return_all: bool = False, **kwargs
    ) -> Union[str, List[str]]:
        if not is_input_valid(text, max_chars=500):
            raise TranslationNotFound(text)

        text = text.strip()
        if self._same_source_target() or is_empty(text):
            return text

        params = dict(self._url_params)
        params["langpair"] = f"{self._source}|{self._target}"
        if self.payload_key:
            params[self.payload_key] = text
        if self.email:
            params["de"] = self.email

        response = self._session.get(
            self._base_url,
            params=params,
            proxies=self.proxies,
            timeout=self._timeout,
        )
        try:
            if response.status_code == 429:
                detail = _extract_mymemory_429_detail(response)
                if _is_mymemory_quota_message(detail):
                    raise QuotaExceededError(
                        f"{detail} Set TRANSLATOR_PROVIDER=google in .env or wait for quota reset."
                    )
                retry_after = _parse_retry_after(response.headers.get("Retry-After"))
                raise RateLimitError(
                    f"MyMemory rate limit (HTTP 429): {detail or 'Too many requests'}",
                    retry_after=retry_after,
                )

            if request_failed(status_code=response.status_code):
                raise RequestError()

            data = response.json()
        finally:
            response.close()

        if not data:
            raise TranslationNotFound(text)

        response_data = data.get("responseData") or {}
        translation = response_data.get("translatedText")
        all_matches = data.get("matches", [])

        if data.get("responseStatus") == 429 or (
            isinstance(translation, str) and _is_mymemory_quota_message(translation)
        ):
            detail = str(translation or data.get("responseDetails") or "Quota exceeded").strip()
            raise QuotaExceededError(
                f"{detail} Set TRANSLATOR_PROVIDER=google in .env or wait for quota reset."
            )

        if translation:
            if not return_all:
                return translation
            return [translation] + list(all_matches)

        matches = (match["translation"] for match in all_matches if match.get("translation"))
        next_match = next(matches, None)
        if not next_match:
            raise TranslationNotFound(text)
        return next_match if not return_all else list(all_matches)


class RateLimitedTranslator:
    """Wraps a translator with adaptive request pacing, 429 retries, and optional disk cache."""

    def __init__(
        self,
        translator: TranslatorProtocol,
        min_interval: float = MIN_REQUEST_INTERVAL,
        max_interval: float = MAX_ADAPTIVE_INTERVAL,
        max_retries: int = MAX_RETRIES,
        retry_base_delay: float = RETRY_BASE_DELAY,
        max_retry_delay: float = MAX_RETRY_DELAY,
        sleep_fn: Callable[[float], None] = time.sleep,
        monotonic_fn: Callable[[], float] = time.monotonic,
        cache_path: Optional[Union[str, Path]] = None,
        cache_namespace: str = "",
    ) -> None:
        if min_interval < 0 or max_interval < 0:
            raise ValueError("min_interval and max_interval must be non-negative")
        if max_retries < 0:
            raise ValueError("max_retries must be non-negative")
        if retry_base_delay < 0 or max_retry_delay < 0:
            raise ValueError("retry delays must be non-negative")

        self.translator = translator
        self.min_interval = min_interval
        self.max_interval = max(max_interval, min_interval)
        self.max_retries = max_retries
        self.retry_base_delay = retry_base_delay
        self.max_retry_delay = max_retry_delay
        self._sleep = sleep_fn
        self._monotonic = monotonic_fn
        self._last_request_at: Optional[float] = None
        self._cache_path = Path(cache_path) if cache_path else None
        self._cache_namespace = cache_namespace
        self._cache: dict[str, str] = self._load_cache()

    def _cache_key(self, text: str) -> str:
        return f"{self._cache_namespace}:{text}" if self._cache_namespace else text

    def _load_cache(self) -> dict[str, str]:
        if not self._cache_path or not self._cache_path.is_file():
            return {}
        try:
            raw = json.loads(self._cache_path.read_text(encoding="utf-8"))
        except (OSError, ValueError):
            return {}
        if not isinstance(raw, dict):
            return {}
        return {str(k): str(v) for k, v in raw.items() if isinstance(v, str)}

    def _save_cache(self) -> None:
        if not self._cache_path:
            return
        self._cache_path.parent.mkdir(parents=True, exist_ok=True)
        tmp_path = self._cache_path.with_name(f"{self._cache_path.name}.tmp")
        tmp_path.write_text(
            json.dumps(self._cache, ensure_ascii=False, indent=2),
            encoding="utf-8",
        )
        os.replace(tmp_path, self._cache_path)

    def _wait_for_slot(self) -> None:
        if self.min_interval <= 0 or self._last_request_at is None:
            return
        elapsed = self._monotonic() - self._last_request_at
        remaining = self.min_interval - elapsed
        if remaining > 0:
            self._sleep(remaining)

    def translate(self, text: str) -> str:
        key = self._cache_key(text)
        if key in self._cache:
            return self._cache[key]

        for attempt in range(self.max_retries + 1):
            self._wait_for_slot()
            try:
                result = self.translator.translate(text)
            except (TooManyRequests, RequestError, requests.exceptions.RequestException) as exc:
                self._last_request_at = self._monotonic()
                if attempt >= self.max_retries:
                    raise
                if self.min_interval > 0:
                    self.min_interval = min(
                        max(self.min_interval * 2, 1.0),
                        self.max_interval,
                    )
                backoff = min(
                    self.retry_base_delay * (2**attempt),
                    self.max_retry_delay,
                )
                retry_after = getattr(exc, "retry_after", None)
                delay = max(backoff, retry_after or 0.0)
                self._sleep(delay)
            else:
                self._last_request_at = self._monotonic()
                if (
                    isinstance(result, str)
                    and result.strip()
                    and not _is_mymemory_quota_message(result)
                ):
                    self._cache[key] = result
                    self._save_cache()
                return result

        raise RuntimeError("Exceeded retry loop unexpectedly")

    def translate_batch(self, batch: list[str]) -> list[str]:
        return [self.translate(item) for item in batch]


class FallbackTranslator:
    """Uses primary translator and switches permanently to fallback on QuotaExceededError."""

    def __init__(
        self,
        primary: TranslatorProtocol,
        fallback_factory: Callable[[], TranslatorProtocol],
    ) -> None:
        self.primary = primary
        self._fallback_factory = fallback_factory
        self._fallback: Optional[TranslatorProtocol] = None

    def translate(self, text: str) -> str:
        if self._fallback is not None:
            return self._fallback.translate(text)
        try:
            return self.primary.translate(text)
        except QuotaExceededError:
            print("MyMemory quota exceeded; switching to GoogleTranslator fallback.")
            self._fallback = self._fallback_factory()
            return self._fallback.translate(text)


def _fits_limit(text: str, max_chars: int, max_bytes: int) -> bool:
    return len(text) <= max_chars and len(text.encode("utf-8")) <= max_bytes


def _split_keeping_delimiter(text: str, pattern: re.Pattern[str]) -> list[str]:
    parts: list[str] = []
    start = 0
    for match in pattern.finditer(text):
        part = text[start : match.end(1)].strip()
        if part:
            parts.append(part)
        start = match.end()
    tail = text[start:].strip()
    if tail:
        parts.append(tail)
    return parts


def _split_by_chars(text: str, max_chars: int, max_bytes: int) -> list[str]:
    chunks: list[str] = []
    buf = ""
    for ch in text:
        candidate = buf + ch
        if buf and not _fits_limit(candidate, max_chars, max_bytes):
            chunks.append(buf)
            buf = ch
        else:
            buf = candidate
    if buf:
        chunks.append(buf)
    return chunks


def _split_into_fitting_units(
    text: str, level: int, max_chars: int, max_bytes: int
) -> list[str]:
    if _fits_limit(text, max_chars, max_bytes):
        return [text]

    if level == 0:
        parts = [line.strip() for line in text.splitlines() if line.strip()]
    elif level == 1:
        parts = _split_keeping_delimiter(text, _SENTENCE_BREAK)
    elif level == 2:
        parts = _split_keeping_delimiter(text, _CLAUSE_BREAK)
    elif level == 3:
        parts = text.split()
    else:
        return _split_by_chars(text, max_chars, max_bytes)

    if len(parts) <= 1:
        return _split_into_fitting_units(text, level + 1, max_chars, max_bytes)

    units: list[str] = []
    for part in parts:
        units.extend(_split_into_fitting_units(part, level + 1, max_chars, max_bytes))
    return units


def split_text(
    text: str, max_chars: int = MAX_CHARS, max_bytes: int = MAX_BYTES
) -> list[str]:
    """Split text into chunks within MyMemory's character and UTF-8 byte limits."""
    if max_chars < 1:
        raise ValueError("max_chars must be at least 1")
    if max_bytes < 4:
        raise ValueError("max_bytes must be at least 4 to fit any UTF-8 character")

    stripped = text.strip()
    if not stripped:
        return []
    if _fits_limit(stripped, max_chars, max_bytes):
        return [stripped]

    units = _split_into_fitting_units(stripped, 0, max_chars, max_bytes)
    chunks: list[str] = []
    current = ""
    for unit in units:
        candidate = f"{current} {unit}" if current else unit
        if _fits_limit(candidate, max_chars, max_bytes):
            current = candidate
        else:
            if current:
                chunks.append(current)
            current = unit
    if current:
        chunks.append(current)
    return chunks


def translate_text(
    translator: TranslatorProtocol,
    text: str,
    max_chars: int = MAX_CHARS,
    max_bytes: int = MAX_BYTES,
) -> str:
    """Translate text of arbitrary length by chunking within provider limits."""
    if not text or not text.strip():
        return text

    chunks = split_text(text, max_chars=max_chars, max_bytes=max_bytes)
    translated_chunks: list[str] = []
    for chunk in chunks:
        translated = translator.translate(chunk)
        if not isinstance(translated, str) or not translated.strip():
            raise RuntimeError(
                f"Empty or invalid translation returned for chunk: {chunk!r}"
            )
        if _is_mymemory_quota_message(translated):
            raise QuotaExceededError(
                f"{translated.strip()} Set TRANSLATOR_PROVIDER=google in .env or wait for quota reset."
            )
        translated_chunks.append(translated.strip())
    return " ".join(translated_chunks)


def set_paragraph_text(paragraph: Paragraph, new_text: str) -> None:
    """Replace paragraph text while preserving embedded drawings and base run styling."""
    text_runs = [run for run in paragraph.runs if run.text]
    if not text_runs:
        paragraph.text = new_text
        return

    target_run = next((run for run in text_runs if run.text.strip()), text_runs[0])
    for run in text_runs:
        run.text = new_text if run is target_run else ""


def translate_document(
    input_path: Union[str, Path],
    output_path: Union[str, Path],
    translator: TranslatorProtocol,
    max_chars: int = MAX_CHARS,
    max_bytes: int = MAX_BYTES,
    min_interval: float = MIN_REQUEST_INTERVAL,
    max_retries: int = MAX_RETRIES,
) -> int:
    """Translate all non-empty body and table paragraphs in a .docx file."""
    active_translator: TranslatorProtocol = (
        translator
        if isinstance(translator, (RateLimitedTranslator, FallbackTranslator))
        else RateLimitedTranslator(
            translator,
            min_interval=min_interval,
            max_retries=max_retries,
        )
    )
    doc = Document(str(input_path))
    translated_count = 0

    def _process_paragraphs(paragraphs: list[Paragraph]) -> None:
        nonlocal translated_count
        for para in paragraphs:
            if para.text.strip():
                translated_count += 1
                print(f"Paragraph {translated_count} : {para.text}")
                translated = translate_text(
                    active_translator,
                    para.text,
                    max_chars=max_chars,
                    max_bytes=max_bytes,
                )
                set_paragraph_text(para, translated)

    _process_paragraphs(doc.paragraphs)
    for table in doc.tables:
        for row in table.rows:
            for cell in row.cells:
                _process_paragraphs(cell.paragraphs)

    doc.save(str(output_path))
    return translated_count


def _parse_env_value(raw_value: str) -> str:
    value = raw_value.strip()
    if value and value[0] in ('"', "'"):
        quote = value[0]
        closing = value.find(quote, 1)
        if closing != -1:
            return value[1:closing]
    if " #" in value:
        value = value.split(" #", 1)[0].rstrip()
    return value


def load_dotenv(env_path: Union[str, Path] = DEFAULT_ENV_PATH) -> dict[str, str]:
    """Load key=value pairs from a .env file into os.environ without overwriting existing vars."""
    path = Path(env_path)
    if not path.is_file():
        return {}

    loaded: dict[str, str] = {}
    for raw_line in path.read_text(encoding="utf-8-sig").splitlines():
        line = raw_line.strip()
        if not line or line.startswith("#"):
            continue
        if line.startswith("export "):
            line = line[len("export ") :].lstrip()
        if "=" not in line:
            continue
        key, raw_value = line.split("=", 1)
        key = key.strip()
        if not key:
            continue
        value = _parse_env_value(raw_value)
        loaded[key] = value
        os.environ.setdefault(key, value)
    return loaded


def get_mymemory_email(env_path: Union[str, Path] = DEFAULT_ENV_PATH) -> Optional[str]:
    """Load .env if present and return MYMEMORY_EMAIL, or None if unset/blank."""
    load_dotenv(env_path)
    email = os.getenv("MYMEMORY_EMAIL", "").strip()
    return email or None


def build_translator_from_env(
    env_path: Union[str, Path] = DEFAULT_ENV_PATH,
    cache_path: Optional[Union[str, Path]] = DEFAULT_CACHE_PATH,
) -> tuple[TranslatorProtocol, int, int]:
    """Build the configured translator and its chunk limits from .env / environment."""
    load_dotenv(env_path)
    provider = os.getenv("TRANSLATOR_PROVIDER", "mymemory").strip().lower() or "mymemory"
    if provider == "mymemory":
        email = get_mymemory_email(env_path)
        base_translator: TranslatorProtocol = SafeMyMemoryTranslator(
            source="en-US",
            target="sw-KE",
            email=email,
        )
        return (
            RateLimitedTranslator(
                base_translator,
                cache_path=cache_path,
                cache_namespace="en-US->sw-KE",
            ),
            MAX_CHARS,
            MAX_BYTES,
        )
    if provider == "google":
        base_translator = GoogleTranslator(source="en", target="sw")
        return (
            RateLimitedTranslator(
                base_translator,
                min_interval=0.5,
                cache_path=cache_path,
                cache_namespace="en->sw",
            ),
            GOOGLE_MAX_CHARS,
            GOOGLE_MAX_BYTES,
        )
    if provider == "auto":
        email = get_mymemory_email(env_path)
        primary = RateLimitedTranslator(
            SafeMyMemoryTranslator(source="en-US", target="sw-KE", email=email),
            cache_path=cache_path,
            cache_namespace="en-US->sw-KE",
        )
        return (
            FallbackTranslator(
                primary,
                lambda: RateLimitedTranslator(
                    GoogleTranslator(source="en", target="sw"),
                    min_interval=0.5,
                    cache_path=cache_path,
                    cache_namespace="en->sw",
                ),
            ),
            MAX_CHARS,
            MAX_BYTES,
        )
    raise ValueError(
        f"Unsupported TRANSLATOR_PROVIDER: {provider!r}. Expected 'mymemory', 'google', or 'auto'."
    )


def main() -> None:
    translator, max_chars, max_bytes = build_translator_from_env()
    translate_document(
        SOURCE_DOCX,
        OUTPUT_DOCX,
        translator,
        max_chars=max_chars,
        max_bytes=max_bytes,
    )
    print("Document saved successfully")


if __name__ == "__main__":
    main()
