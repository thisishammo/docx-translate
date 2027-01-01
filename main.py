import os
import re
from pathlib import Path
from typing import Protocol, Union

from deep_translator import MyMemoryTranslator
from docx import Document
from docx.text.paragraph import Paragraph

MAX_CHARS = 499
MAX_BYTES = 499
SOURCE_DOCX = Path("Project.pdf1.docx")
OUTPUT_DOCX = Path("translated.docx")
DEFAULT_ENV_PATH = Path(__file__).resolve().parent / ".env"

_SENTENCE_BREAK = re.compile(r'([.!?…]+["”’\')\]]*)\s+')
_CLAUSE_BREAK = re.compile(r'([,;:\u2014]+["”’\')\]]*)\s+')


class TranslatorProtocol(Protocol):
    def translate(self, text: str) -> str: ...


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
        if translated.startswith("MYMEMORY WARNING:"):
            raise RuntimeError(translated)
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
) -> int:
    """Translate all non-empty body and table paragraphs in a .docx file."""
    doc = Document(str(input_path))
    translated_count = 0

    def _process_paragraphs(paragraphs: list[Paragraph]) -> None:
        nonlocal translated_count
        for para in paragraphs:
            if para.text.strip():
                translated_count += 1
                print(f"Paragraph {translated_count} : {para.text}")
                translated = translate_text(
                    translator,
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
    for raw_line in path.read_text(encoding="utf-8").splitlines():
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


def get_mymemory_email(env_path: Union[str, Path] = DEFAULT_ENV_PATH) -> Union[str, None]:
    """Load .env if present and return MYMEMORY_EMAIL, or None if unset/blank."""
    load_dotenv(env_path)
    email = os.getenv("MYMEMORY_EMAIL", "").strip()
    return email or None


def main() -> None:
    email = get_mymemory_email()
    translator = MyMemoryTranslator(source="en-US", target="sw-KE", email=email)
    translate_document(SOURCE_DOCX, OUTPUT_DOCX, translator)
    print("Document saved successfully")


if __name__ == "__main__":
    main()
