"""Чтение входного документа требований: PDF / Markdown / TXT."""
from __future__ import annotations

from pathlib import Path

SUPPORTED_EXTENSIONS = (".pdf", ".md", ".markdown", ".txt")


class DocumentError(ValueError):
    """Ошибка чтения входного документа."""


def _read_pdf(path: Path) -> str:
    try:
        import pdfplumber
    except ImportError as exc:  # pragma: no cover
        raise DocumentError(
            "Для чтения PDF установите зависимости: pip install -r requirements.txt"
        ) from exc

    parts: list[str] = []
    with pdfplumber.open(path) as pdf:
        for number, page in enumerate(pdf.pages, start=1):
            text = page.extract_text() or ""
            parts.append(f"=== Страница {number} ===\n{text}")
    text = "\n\n".join(parts).strip()
    if not text:
        raise DocumentError(
            "PDF не содержит текстового слоя (вероятно, это сканированное изображение). "
            "Агент работает с текстовыми PDF; передайте документ в формате .md или .txt."
        )
    return text


def _read_text(path: Path) -> str:
    return path.read_text(encoding="utf-8", errors="replace").strip()


def read_document(path: Path) -> tuple[str, str]:
    """Читает документ и возвращает пару (текст, имя файла).

    Поддерживаются форматы: .pdf, .md/.markdown, .txt.
    """
    if not path.exists():
        raise DocumentError(f"Файл не найден: {path}")
    if not path.is_file():
        raise DocumentError(f"Это не файл: {path}")

    ext = path.suffix.lower()
    if ext not in SUPPORTED_EXTENSIONS:
        supported = ", ".join(SUPPORTED_EXTENSIONS)
        raise DocumentError(
            f"Неподдерживаемый формат «{ext}». Поддерживаются: {supported}"
        )

    if ext == ".pdf":
        text = _read_pdf(path)
    else:
        text = _read_text(path)

    if not text:
        raise DocumentError("Документ пустой — проверять нечего.")
    return text, path.name
