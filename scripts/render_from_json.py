"""Отрендерить фирменный отчёт из JSON-профиля кандидата.

Запуск:
  python scripts/render_from_json.py profile.json \
      --position "Юрист" --client-company "NBT" \
      [--summary ...] [--motivation ...] [--compensation ...] \
      [--report-date "10 июня, 2026"] [--out отчёт.docx]

profile.json должен соответствовать схеме app.schema.CandidateProfile.
"""
import argparse
import json
import sys
from datetime import date
from pathlib import Path

sys.path.insert(0, str(Path(__file__).resolve().parent.parent))

from app.render import render_report  # noqa: E402
from app.schema import CandidateProfile  # noqa: E402


def main() -> None:
    ap = argparse.ArgumentParser()
    ap.add_argument("profile_json")
    ap.add_argument("--position", default="", help="пусто — строка позиции не выводится")
    ap.add_argument("--client-company", default="", help="пусто — клиент не упоминается")
    ap.add_argument("--summary", default="")
    ap.add_argument("--motivation", default="")
    ap.add_argument("--compensation", default="")
    ap.add_argument("--report-date", default="")
    ap.add_argument("--lang", default="ru", choices=["ru", "en"], help="язык шаблона")
    ap.add_argument("--out", default="")
    args = ap.parse_args()

    profile = CandidateProfile.model_validate(
        json.loads(Path(args.profile_json).read_text(encoding="utf-8"))
    )

    out = args.out
    if not out:
        surname = profile.candidate_name.split()[-1] if profile.candidate_name else "Candidate"
        out = f"{surname} CV Rus {date.today():%m-%Y}.docx"

    path = render_report(
        profile,
        position=args.position,
        client_company=args.client_company,
        summary=args.summary,
        motivation=args.motivation,
        compensation=args.compensation,
        report_date=args.report_date,
        lang=args.lang,
        out_path=out,
    )
    print(f"Готово: {path.resolve()}")


if __name__ == "__main__":
    main()
