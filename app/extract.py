"""Извлечение структурированных данных кандидата из сырого CV через Claude API.

docx/txt/md конвертируются в текст (mammoth), PDF отправляется в API нативно.
"""
import base64
import io

import anthropic
import mammoth

from .schema import CandidateProfile

MODEL = "claude-opus-4-8"

SYSTEM_PROMPT = """\
Ты — ассистент кадрового агентства, специализирующегося на подборе юристов и руководителей.
Тебе дают сырое CV кандидата (часто на английском, в произвольном формате).
Твоя задача — извлечь из него структурированные данные для фирменного отчёта агентства.

Что РЕЗАТЬ безжалостно (в отчёт не попадает никогда): самоописания и самооценки
(Summary, «Профиль», «Компетенции», «Личностные качества», «О себе»), контакты
(телефон, имейл, адрес, LinkedIn), фото, картинки/диаграммы, топ-навыки из LinkedIn.
Вычленяются исключительно: места работы, должности, обязанности, проекты,
достижения, образование, языки, профессиональные статусы.

Правила:
- Весь вывод на русском языке. Английские названия компаний и вузов сохраняй латиницей,
  но описания, должности и обязанности переводи на профессиональный русский.
- Названия компаний и вузов — ЗАГЛАВНЫМИ БУКВАМИ. Город — только если есть в CV.
- Ничего не выдумывай: если данных нет — пустая строка; нет месяца — только год.
- company_desc: описание компании (отрасль, масштаб, рейтинги) вычленяй из текста
  кандидата, даже если он смешал его с обязанностями.
- Буллеты: сжатый деловой стиль, с маленькой буквы, «;» в конце (последний — «.»);
  когда у пункта есть перечисление деталей — используй подпункты level=1.
  Сплошной текст без структуры сам разбивай на буллеты по смыслу.
- extra_sections создавай, когда в CV есть содержательный материал вне мест работы:
  список проектов -> «ИЗБРАННЫЕ ПРОЕКТЫ»; публикации -> «ВЫСТУПЛЕНИЯ И ПУБЛИКАЦИИ»;
  ассоциации/преподавание -> «ПРОФЕССИОНАЛЬНАЯ СОЦИАЛИЗАЦИЯ». Если материала мало —
  не создавай раздел. По умолчанию кратко.
- Даты приводи к формату «Месяц ГГГГ» («present» -> «наст. время»).
"""


_IMG_RE = __import__("re").compile(r"!\[[^\]]*\]\([^)]*\)")


def _docx_to_text(data: bytes) -> str:
    result = mammoth.convert_to_markdown(io.BytesIO(data))
    # фото и прочие картинки в CV не нужны (и раздувают текст base64-мусором)
    return _IMG_RE.sub("", result.value)


def extract_profile(
    file_bytes: bytes,
    filename: str,
    extra_context: str = "",
    client: anthropic.Anthropic | None = None,
) -> CandidateProfile:
    """Один структурированный вызов Claude: сырое CV -> CandidateProfile."""
    client = client or anthropic.Anthropic()

    name = filename.lower()
    user_content: list[dict] = []

    if name.endswith(".pdf"):
        user_content.append({
            "type": "document",
            "source": {
                "type": "base64",
                "media_type": "application/pdf",
                "data": base64.standard_b64encode(file_bytes).decode(),
            },
        })
        cv_note = "CV кандидата приложено документом."
    elif name.endswith(".docx"):
        cv_note = "CV кандидата:\n\n" + _docx_to_text(file_bytes)
    else:  # txt / md
        cv_note = "CV кандидата:\n\n" + file_bytes.decode("utf-8", errors="replace")

    prompt = cv_note
    if extra_context.strip():
        prompt += (
            "\n\nДополнительный контекст от рекрутера (учти при извлечении):\n"
            + extra_context.strip()
        )
    user_content.append({"type": "text", "text": prompt})

    response = client.messages.parse(
        model=MODEL,
        max_tokens=16000,
        thinking={"type": "adaptive"},
        system=SYSTEM_PROMPT,
        messages=[{"role": "user", "content": user_content}],
        output_format=CandidateProfile,
    )
    return response.parsed_output
