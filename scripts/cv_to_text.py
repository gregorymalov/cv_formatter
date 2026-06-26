"""Извлечь текст из сырого CV (docx -> markdown, pdf -> текст, txt/md -> как есть).

Картинки (включая фото кандидата) отбрасываются.

Запуск: python scripts/cv_to_text.py <файл>
"""
import re
import sys
from pathlib import Path

sys.path.insert(0, str(Path(__file__).resolve().parent.parent))

_IMG_RE = re.compile(r"!\[[^\]]*\]\([^)]*\)")


def main() -> None:
    path = Path(sys.argv[1])
    suffix = path.suffix.lower()
    if suffix == ".docx":
        from app.extract import _docx_to_text
        print(_IMG_RE.sub("", _docx_to_text(path.read_bytes())))
    elif suffix == ".pdf":
        from pypdf import PdfReader
        reader = PdfReader(str(path))
        print("\n".join((p.extract_text() or "") for p in reader.pages))
    elif suffix in (".txt", ".md"):
        print(path.read_text(encoding="utf-8", errors="replace"))
    else:
        sys.exit(f"Формат {suffix} не поддерживается (допустимы: docx, pdf, txt, md).")


if __name__ == "__main__":
    main()
