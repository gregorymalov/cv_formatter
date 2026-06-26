"""Pydantic-схема структурированных данных кандидата.

Это контракт между LLM-извлечением и docx-рендерингом:
Claude возвращает строго этот JSON, docxtpl кладёт его в шаблон.
"""
from pydantic import BaseModel, Field, field_validator


class Bullet(BaseModel):
    text: str = Field(description="Текст пункта, с маленькой буквы, без маркера")
    level: int = Field(default=0, description="0 — обычный пункт (▪), 1 — вложенный подпункт (○)")


class Job(BaseModel):
    date_from: str = Field(description="Начало работы, формат «Месяц ГГГГ» (или просто год, если месяца нет в CV)")
    date_to: str = Field(description="Окончание, «Месяц ГГГГ» / год / «наст. время» (для англ. отчёта — «To Date»)")
    company_line: str = Field(description="Название компании ЗАГЛАВНЫМИ + город (город — только если есть в CV)")
    company_desc: str = Field(default="", description="Одно предложение о компании (отрасль, масштаб, рейтинги). Пустая строка, если в CV нет данных")
    title: str = Field(description="Должность")
    bullets: list[Bullet] = Field(description="Обязанности и достижения; вложенные подпункты — level=1")

    @field_validator("bullets", mode="before")
    @classmethod
    def _coerce_bullets(cls, v):
        return [{"text": b} if isinstance(b, str) else b for b in v]


class Education(BaseModel):
    year: str = Field(description="Год окончания")
    institution: str = Field(default="", description="Название вуза ЗАГЛАВНЫМИ; пустая строка, если вуз в CV не назван")
    degree: str = Field(description="Факультет / специальность / степень")


class SectionItem(BaseModel):
    title: str = Field(default="", description="Жирный подзаголовок элемента (например, название проекта); пустая строка, если не нужен")
    text: str = Field(description="Текст элемента (можно с переносами строк)")


class ExtraSection(BaseModel):
    heading: str = Field(description="Название раздела для левой колонки, напр. «ИЗБРАННЫЕ ПРОЕКТЫ», «ВЫСТУПЛЕНИЯ И ПУБЛИКАЦИИ»")
    items: list[SectionItem] = Field(description="Элементы раздела")


class CandidateProfile(BaseModel):
    candidate_name: str = Field(description="Имя Фамилия (для рус. отчёта — по-русски)")
    jobs: list[Job] = Field(description="Опыт работы, от последнего к раннему")
    extra_sections: list[ExtraSection] = Field(
        default_factory=list,
        description="Дополнительные разделы между опытом и образованием (избранные проекты, публикации и т.п.). Только если в CV есть содержательный материал",
    )
    education: list[Education] = Field(description="Образование, от позднего к раннему")
    languages: str = Field(description="Языки одной строкой: «Английский – свободный, французский – средний»")
    birth_date: str = Field(default="", description="Дата рождения ДД.ММ.ГГГГ, пустая строка если нет в CV")
    additional_info: str = Field(default="", description="Доп. строка для блока Additional information (адвокатский статус и т.п.); используется в англ. шаблоне")
    summary_draft: str = Field(description="Черновик раздела «Заключение»: 2–4 нейтральных предложения о кандидате на основе CV (опыт в годах, ключевая экспертиза)")
