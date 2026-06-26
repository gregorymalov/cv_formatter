"""Рендеринг профиля кандидата в фирменный docx по шаблону docxtpl."""
from datetime import date
from pathlib import Path

from docxtpl import DocxTemplate, Listing

from .schema import CandidateProfile

_TPL_DIR = Path(__file__).resolve().parent.parent / "template"
TEMPLATES = {
    "ru": _TPL_DIR / "template_ru.docx",
    "en": _TPL_DIR / "template_en.docx",
}

_RU_MONTHS_GEN = [
    "января", "февраля", "марта", "апреля", "мая", "июня",
    "июля", "августа", "сентября", "октября", "ноября", "декабря",
]
_EN_MONTHS = [
    "January", "February", "March", "April", "May", "June",
    "July", "August", "September", "October", "November", "December",
]


def today_str(lang: str = "ru") -> str:
    d = date.today()
    if lang == "en":
        return f"{_EN_MONTHS[d.month - 1]} {d.day}, {d.year}"
    return f"{d.day} {_RU_MONTHS_GEN[d.month - 1]}, {d.year}"


def render_report(
    profile: CandidateProfile,
    position: str,
    client_company: str,
    summary: str = "",
    motivation: str = "",
    compensation: str = "",
    report_date: str = "",
    lang: str = "ru",
    out_path: str | Path = "report.docx",
) -> Path:
    if lang not in TEMPLATES:
        raise ValueError(f"Неизвестный язык шаблона: {lang!r} (доступны: {list(TEMPLATES)})")
    tpl = DocxTemplate(TEMPLATES[lang])

    sections = []
    for sec in profile.extra_sections:
        # ключ "entries", а не "items": в Jinja sec.items затенялся бы методом dict.items
        sections.append({
            "heading": sec.heading,
            "entries": [{"title": it.title, "text": Listing(it.text)} for it in sec.items],
        })

    placeholder = "…"
    ctx = {
        "candidate_name": profile.candidate_name,
        "position": position,
        "client_company": client_company,
        "report_date": report_date or today_str(lang),
        # Listing сохраняет переносы строк внутри docx
        "summary": Listing(summary or profile.summary_draft),
        "motivation": Listing(motivation or placeholder),
        "compensation": Listing(compensation or placeholder),
        "jobs": [j.model_dump() for j in profile.jobs],
        "extra_sections": sections,
        "education": [e.model_dump() for e in profile.education],
        # пустые значения скрывают соответствующие строки/блоки шаблона
        "languages": profile.languages,
        "birth_date": profile.birth_date,
        "additional_info": profile.additional_info,
    }
    tpl.render(ctx, autoescape=True)
    out_path = Path(out_path)
    tpl.save(out_path)
    return out_path
