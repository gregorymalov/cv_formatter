"""FastAPI: загрузка сырого CV + поля рекрутера -> готовый фирменный docx."""
import tempfile
import urllib.parse
from datetime import date
from pathlib import Path

from fastapi import FastAPI, File, Form, HTTPException, UploadFile
from fastapi.responses import FileResponse
from fastapi.staticfiles import StaticFiles

from .extract import extract_profile
from .render import render_report

app = FastAPI(title="CV Formatter")

ALLOWED_EXT = {".docx", ".pdf", ".txt", ".md"}


@app.post("/api/generate")
async def generate(
    cv_file: UploadFile = File(...),
    position: str = Form(""),
    client_company: str = Form(""),
    summary: str = Form(""),
    motivation: str = Form(""),
    compensation: str = Form(""),
    report_date: str = Form(""),
    extra_context: str = Form(""),
    lang: str = Form("ru"),
):
    ext = Path(cv_file.filename or "").suffix.lower()
    if ext not in ALLOWED_EXT:
        raise HTTPException(400, f"Неподдерживаемый формат: {ext}. Допустимы: {', '.join(sorted(ALLOWED_EXT))}")

    data = await cv_file.read()
    try:
        profile = extract_profile(data, cv_file.filename, extra_context=extra_context)
    except Exception as e:  # noqa: BLE001 — отдаём причину на фронт
        raise HTTPException(502, f"Ошибка извлечения данных из CV: {e}") from e

    out = Path(tempfile.mkdtemp()) / "report.docx"
    render_report(
        profile,
        position=position,
        client_company=client_company,
        summary=summary,
        motivation=motivation,
        compensation=compensation,
        report_date=report_date,
        lang=lang,
        out_path=out,
    )

    surname = profile.candidate_name.split()[-1] if profile.candidate_name else "Candidate"
    fname = f"{surname} CV Rus {date.today():%m-%Y}.docx"
    return FileResponse(
        out,
        media_type="application/vnd.openxmlformats-officedocument.wordprocessingml.document",
        filename=fname,
        headers={"Content-Disposition": f"attachment; filename*=UTF-8''{urllib.parse.quote(fname)}"},
    )


# статичный фронтенд (после API-роутов, чтобы / отдавал index.html)
app.mount("/", StaticFiles(directory=Path(__file__).resolve().parent.parent / "frontend", html=True), name="static")
