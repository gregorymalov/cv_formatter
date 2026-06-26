"""Превращает фирменные примеры CV в docxtpl-шаблоны с Jinja2-плейсхолдерами.

Запуск:
  python scripts/make_template.py ru "Docs/IVANOV Ivan CV Rus 03-2023.docx"  template/template_ru.docx
  python scripts/make_template.py en "Docs/ANTONOVA Maria CV Eng 07-2015.docx" template/template_en.docx

Возможности шаблонов:
- цикл по местам работы (период | компания/описание/должность/буллеты);
- буллеты двух уровней (level 0 -> ▪, level 1 -> ○);
- произвольные доп. разделы (extra_sections) с заголовком в левой колонке —
  между опытом работы и образованием;
- цикл по образованию; титульные текстбоксы.
"""
import re
import sys
from copy import deepcopy

import docx
from docx.oxml.ns import qn

W_P = qn("w:p")
W_R = qn("w:r")
W_T = qn("w:t")
W_TR = qn("w:tr")
W_TC = qn("w:tc")
W_PPR = qn("w:pPr")
W_RPR = qn("w:rPr")


# ---------- базовые помощники ----------

def para_text(p_elem):
    return "".join(t.text or "" for t in p_elem.iter(W_T))


def collapse_para(p_elem, new_text):
    """Оставляет первый ран (с его форматированием), кладёт в него new_text."""
    runs = p_elem.findall(W_R)
    if not runs:
        r = p_elem.makeelement(W_R, {})
        p_elem.append(r)
        runs = [r]
    first = runs[0]
    for t in first.findall(W_T):
        first.remove(t)
    t = first.makeelement(W_T, {qn("xml:space"): "preserve"})
    t.text = new_text
    first.append(t)
    for r in runs[1:]:
        p_elem.remove(r)


def make_tag_para(proto_p, tag):
    """Новый абзац на основе proto_p, содержащий только tag (служебный тег docxtpl)."""
    p = deepcopy(proto_p)
    for r in p.findall(W_R):
        p.remove(r)
    r = p.makeelement(W_R, {})
    t = p.makeelement(W_T, {})
    t.text = tag
    r.append(t)
    p.append(r)
    return p


def set_cell_tag_row(src_row_tr, tag):
    """Копия строки таблицы, очищенная от текста; в первой ячейке — только tag."""
    new_tr = deepcopy(src_row_tr)
    paras = new_tr.findall(".//" + W_P)
    for p in paras:
        for r in p.findall(W_R):
            p.remove(r)
    first_p = paras[0]
    r = first_p.makeelement(W_R, {})
    t = first_p.makeelement(W_T, {})
    t.text = tag
    r.append(t)
    first_p.append(r)
    for tc in new_tr.findall(W_TC):
        for extra in tc.findall(W_P)[1:]:
            tc.remove(extra)
    return new_tr


def set_ilvl(p_elem, level):
    """Выставить уровень нумерации (w:ilvl) абзацу-буллету."""
    ppr = p_elem.find(W_PPR)
    numpr = ppr.find(qn("w:numPr"))
    ilvl = numpr.find(qn("w:ilvl"))
    if ilvl is None:
        ilvl = numpr.makeelement(qn("w:ilvl"), {})
        numpr.insert(0, ilvl)
    ilvl.set(qn("w:val"), str(level))


def build_bullets_block(bullet_p, empty_proto):
    """Заменяет один абзац-буллет конструкцией:
    {%p for b in job.bullets %} / {%p if b.level == 0 %} / ▪ {{ b.text }}
    / {%p else %} / ○ {{ b.text }} / {%p endif %} / {%p endfor %}
    """
    collapse_para(bullet_p, "{{ b.text }}")
    lvl1_p = deepcopy(bullet_p)
    set_ilvl(lvl1_p, 1)

    bullet_p.addprevious(make_tag_para(empty_proto, "{%p for b in job.bullets %}"))
    bullet_p.addprevious(make_tag_para(empty_proto, "{%p if b.level == 0 %}"))
    bullet_p.addnext(make_tag_para(empty_proto, "{%p endfor %}"))
    bullet_p.addnext(make_tag_para(empty_proto, "{%p endif %}"))
    bullet_p.addnext(lvl1_p)
    bullet_p.addnext(make_tag_para(empty_proto, "{%p else %}"))


def build_extra_sections_rows(tbl, anchor_tr, heading_row_tr, spacer_row_tr,
                              title_proto, text_proto, empty_proto, after=True):
    """Вставляет блок строк для extra_sections относительно anchor_tr:

    {%tr for sec in extra_sections %}
    [строка-заголовок: C0 = {{ sec.heading }}]
    [строка-контент:  C1 = цикл по items: жирный title + text + отступ]
    [строка-отступ]
    {%tr endfor %}
    """
    # строка-заголовок
    head_tr = deepcopy(heading_row_tr)
    head_paras = [p for p in head_tr.findall(W_TC)[0].findall(W_P)]
    collapse_para(head_paras[0], "{{ sec.heading }}")
    for tc in head_tr.findall(W_TC)[1:]:
        for p in tc.findall(W_P):
            for r in p.findall(W_R):
                p.remove(r)

    # строка-контент на основе строки-отступа
    content_tr = deepcopy(spacer_row_tr)
    tcs = content_tr.findall(W_TC)
    c1 = tcs[1] if len(tcs) > 1 else tcs[0]
    for p in c1.findall(W_P)[1:]:
        c1.remove(p)
    base_p = c1.findall(W_P)[0]
    seq = [
        make_tag_para(empty_proto, "{%p for it in sec.entries %}"),
        make_tag_para(empty_proto, "{%p if it.title %}"),
        (lambda p: (collapse_para(p, "{{ it.title }}"), p)[1])(deepcopy(title_proto)),
        make_tag_para(empty_proto, "{%p endif %}"),
        (lambda p: (collapse_para(p, "{{ it.text }}"), p)[1])(deepcopy(text_proto)),
        deepcopy(empty_proto),
        make_tag_para(empty_proto, "{%p endfor %}"),
    ]
    for el in seq:
        base_p.addprevious(el)
    c1.remove(base_p)

    rows = [
        set_cell_tag_row(spacer_row_tr, "{%tr for sec in extra_sections %}"),
        head_tr,
        content_tr,
        deepcopy(spacer_row_tr),
        set_cell_tag_row(spacer_row_tr, "{%tr endfor %}"),
    ]
    if after:
        for tr in reversed(rows):
            anchor_tr.addnext(tr)
    else:
        for tr in rows:
            anchor_tr.addprevious(tr)


def replace_substrings(body, subs):
    for t in body.iter(W_T):
        if t.text:
            for old, new in subs:
                if old in t.text:
                    t.text = t.text.replace(old, new)


def collapse_by_prefix(d, rules):
    for p in d.paragraphs:
        txt = p.text.strip()
        for prefix, tag in rules:
            if txt.startswith(prefix):
                collapse_para(p._p, tag)


# ---------- русский шаблон (IVANOV) ----------

def build_ru(d):
    body = d.element.body
    collapse_by_prefix(d, [
        ("Иван обладает 20 годами", "{{ summary }}"),
        ("Иван находится в активном поиске", "{{ motivation }}"),
        ("За неполный 2022 год", "{{ compensation }}"),
    ])

    t0 = d.tables[0]
    collapse_para(t0.rows[0].cells[1].paragraphs[0]._p, "{{ candidate_name }}")

    date_cell = t0.rows[2].cells[0]
    collapse_para(date_cell.paragraphs[0]._p, "{{ job.date_from }} –")
    collapse_para(date_cell.paragraphs[1]._p, "{{ job.date_to }}")

    cell = t0.rows[2].cells[1]
    paras = cell.paragraphs
    # прототипы для extra_sections (до изменения ячейки)
    title_proto = deepcopy(paras[2]._p)   # жирный Normal (должность)
    empty_proto = deepcopy(paras[3]._p)   # пустой Normal
    text_proto = deepcopy(paras[3]._p)    # текст без маркера — на основе пустого
    heading_row = deepcopy(t0.rows[1]._tr)  # «профессиональный опыт»
    spacer_row = deepcopy(t0.rows[3]._tr)

    collapse_para(paras[0]._p, "{{ job.company_line }}")
    collapse_para(paras[1]._p, "{{ job.company_desc }}")
    collapse_para(paras[2]._p, "{{ job.title }}")
    bullet_p = paras[4]._p
    tc = bullet_p.getparent()
    build_bullets_block(bullet_p, empty_proto)
    all_ps = tc.findall(W_P)
    endfor_idx = next(i for i, p in enumerate(all_ps) if para_text(p) == "{%p endfor %}")
    for p in all_ps[endfor_idx + 1:]:
        tc.remove(p)

    content_tr = t0.rows[2]._tr
    spacer_tr = t0.rows[3]._tr
    content_tr.addprevious(set_cell_tag_row(spacer_row, "{%tr for job in jobs %}"))
    spacer_tr.addnext(set_cell_tag_row(spacer_row, "{%tr endfor %}"))
    trs = t0._tbl.findall(W_TR)
    # 0 имя, 1 заголовок, 2 for, 3 контент, 4 отступ, 5 endfor, 6.. примеры
    for tr in trs[6:]:
        t0._tbl.remove(tr)

    # extra_sections — в конец таблицы опыта (т.е. перед таблицей образования)
    last_tr = t0._tbl.findall(W_TR)[-1]
    build_extra_sections_rows(t0._tbl, last_tr, heading_row, spacer_row,
                              title_proto, text_proto, empty_proto, after=True)

    # --- образование ---
    t1 = d.tables[1]
    collapse_para(t1.rows[1].cells[0].paragraphs[0]._p, "{{ edu.year }}")
    eps = t1.rows[1].cells[1].paragraphs
    collapse_para(eps[0]._p, "{{ edu.institution }}")
    collapse_para(eps[1]._p, "{{ edu.degree }}")
    tc1 = eps[0]._p.getparent()
    for p in [pp._p for pp in eps[3:]]:
        tc1.remove(p)
    edu_tr = t1.rows[1]._tr
    edu_spacer = deepcopy(t1.rows[3]._tr)
    edu_tr.addprevious(set_cell_tag_row(edu_spacer, "{%tr for edu in education %}"))
    edu_tr.addnext(set_cell_tag_row(edu_spacer, "{%tr endfor %}"))
    trs1 = t1._tbl.findall(W_TR)
    t1._tbl.remove(trs1[4])  # второй пример образования

    trs1 = t1._tbl.findall(W_TR)
    lang_tr, birth_tr = trs1[-2], trs1[-1]
    for p in lang_tr.findall(".//" + W_P):
        if "Иностранные языки" in para_text(p):
            collapse_para(p, "Иностранные языки: {{ languages }}")
    for p in birth_tr.findall(".//" + W_P):
        if "Дата рождения" in para_text(p):
            collapse_para(p, "Дата рождения: {{ birth_date }}")
    # пустые значения -> строки не выводятся вовсе
    lang_tr.addprevious(set_cell_tag_row(lang_tr, "{%tr if languages %}"))
    lang_tr.addnext(set_cell_tag_row(lang_tr, "{%tr endif %}"))
    birth_tr.addprevious(set_cell_tag_row(birth_tr, "{%tr if birth_date %}"))
    birth_tr.addnext(set_cell_tag_row(birth_tr, "{%tr endif %}"))

    # --- титул ---
    date_re = re.compile(r"^\s*\d{1,2}\s+\S+,\s*\d{4}\s*$")
    for p in body.iter(W_P):
        txt = para_text(p)
        if date_re.match(txt) and "марта" in txt:
            collapse_para(p, "{{ report_date }}")
        elif txt.strip().startswith("Кандидат на позицию"):
            # без позиции/клиента части строки опускаются (никаких пустых «»)
            collapse_para(
                p,
                "{% if position %}Кандидат на позицию {{ position }}{% endif %}"
                "{% if position and client_company %}, {% endif %}"
                "{% if client_company %}«{{ client_company }}»{% endif %}",
            )
        elif txt.strip().startswith("Данный отчет подготовлен для"):
            collapse_para(
                p,
                "Данный отчет подготовлен для {% if client_company %}«{{ client_company }}»"
                "{% else %}клиента{% endif %} и может содержать конфиденциальную информацию. "
                "Отчет не подлежит распространению и предназначается исключительно для "
                "представителей компании, принимающих участие в поиске.",
            )
    replace_substrings(body, [
        ("Иван Иванов", "{{ candidate_name }}"),
    ])


# ---------- английский шаблон (ANTONOVA) ----------

def build_en(d):
    body = d.element.body
    collapse_by_prefix(d, [
        ("Maria is a Corporate/M&A Associate", "{{ summary }}"),
        ("Maria is interested in a move in-house", "{{ motivation }}"),
        ("Current compensation:", "{{ compensation }}"),
    ])

    t0 = d.tables[0]
    collapse_para(t0.rows[0].cells[1].paragraphs[0]._p, "{{ candidate_name }}")

    date_cell = t0.rows[2].cells[0]
    collapse_para(date_cell.paragraphs[0]._p, "{{ job.date_from }} –")
    collapse_para(date_cell.paragraphs[1]._p, "{{ job.date_to }}")

    cell = t0.rows[2].cells[1]
    paras = cell.paragraphs
    title_proto = deepcopy(paras[1]._p)       # роль (жирная)
    empty_proto = deepcopy(paras[3]._p)       # пустой
    text_proto = deepcopy(paras[3]._p)
    heading_row = deepcopy(t0.rows[1]._tr)    # «Career History»
    spacer_row = deepcopy(t0.rows[3]._tr)

    collapse_para(paras[0]._p, "{{ job.company_line }}")
    # описание компании (курсив) — нового абзаца в примере нет, создаём из роли
    desc_p = deepcopy(paras[1]._p)
    collapse_para(desc_p, "{{ job.company_desc }}")
    run = desc_p.findall(W_R)[0]
    rpr = run.find(W_RPR)
    if rpr is None:
        rpr = run.makeelement(W_RPR, {})
        run.insert(0, rpr)
    for tag in ("w:b", "w:u"):
        el = rpr.find(qn(tag))
        if el is not None:
            rpr.remove(el)
    if rpr.find(qn("w:i")) is None:
        rpr.append(rpr.makeelement(qn("w:i"), {}))
    paras[0]._p.addnext(desc_p)

    collapse_para(paras[1]._p, "{{ job.title }}")
    paras[2]._p.getparent().remove(paras[2]._p)  # вторая роль (Paralegal)

    cell_ps = cell._tc.findall(W_P)
    # сейчас: company, desc, title, пустой, буллет, ...
    bullet_p = cell_ps[4]
    build_bullets_block(bullet_p, empty_proto)
    all_ps = cell._tc.findall(W_P)
    endfor_idx = next(i for i, p in enumerate(all_ps) if para_text(p) == "{%p endfor %}")
    for p in all_ps[endfor_idx + 1:]:
        cell._tc.remove(p)

    trs = t0._tbl.findall(W_TR)
    content_tr, spacer_tr, edu_head_tr = trs[2], trs[3], trs[4]
    content_tr.addprevious(set_cell_tag_row(spacer_row, "{%tr for job in jobs %}"))
    spacer_tr.addnext(set_cell_tag_row(spacer_row, "{%tr endfor %}"))

    # extra_sections — перед заголовком образования
    build_extra_sections_rows(t0._tbl, edu_head_tr, heading_row, spacer_row,
                              title_proto, text_proto, empty_proto, after=False)

    # образование: контент + отступ в цикл, второй пример удалить
    trs = t0._tbl.findall(W_TR)
    idx_edu_head = next(i for i, tr in enumerate(trs)
                        if "Education" in "".join(t.text or "" for t in tr.iter(W_T)))
    edu_tr, edu_spacer_tr, edu2_tr = trs[idx_edu_head + 1], trs[idx_edu_head + 2], trs[idx_edu_head + 3]
    tcs = edu_tr.findall(W_TC)
    collapse_para(tcs[0].findall(W_P)[0], "{{ edu.year }}")
    eps = tcs[1].findall(W_P)
    collapse_para(eps[0], "{{ edu.institution }}")
    collapse_para(eps[1], "{{ edu.degree }}")
    for p in eps[2:]:
        tcs[1].remove(p)
    edu_tr.addprevious(set_cell_tag_row(spacer_row, "{%tr for edu in education %}"))
    edu_spacer_tr.addnext(set_cell_tag_row(spacer_row, "{%tr endfor %}"))
    t0._tbl.remove(edu2_tr)

    # дополнительная информация (пустые значения -> строки скрываются)
    t1 = d.tables[1]
    for tr in t1._tbl.findall(W_TR):
        row_txt = "".join(t.text or "" for t in tr.iter(W_T))
        if "Languages:" in row_txt:
            for p in tr.findall(".//" + W_P):
                if "Languages:" in para_text(p):
                    collapse_para(p, "Languages: {{ languages }}")
            tr.addprevious(set_cell_tag_row(tr, "{%tr if languages %}"))
            tr.addnext(set_cell_tag_row(tr, "{%tr endif %}"))
        elif "Admitted to the Bar" in row_txt:
            for p in tr.findall(".//" + W_P):
                if "Admitted to the Bar" in para_text(p):
                    collapse_para(p, "{{ additional_info }}")
            tr.addprevious(set_cell_tag_row(tr, "{%tr if additional_info %}"))
            tr.addnext(set_cell_tag_row(tr, "{%tr endif %}"))

    # титул
    for p in body.iter(W_P):
        txt = para_text(p)
        if re.match(r"^\s*July 16, 2015\s*$", txt):
            collapse_para(p, "{{ report_date }}")
        elif txt.strip().startswith("Report for the position of"):
            collapse_para(p, "{% if position %}Report for the position of {{ position }}{% endif %}")
        elif txt.strip() == "Starfish Private Equity":
            collapse_para(p, "{{ client_company }}")
    # в дисклеймере остаётся упоминание клиента — подставляем с фолбэком
    replace_substrings(body, [
        ("Maria Antonova", "{{ candidate_name }}"),
        ("Starfish Private Equity",
         "{% if client_company %}{{ client_company }}{% else %}the client{% endif %}"),
    ])


BUILDERS = {"ru": build_ru, "en": build_en}


def main(lang, src, dst):
    d = docx.Document(src)
    BUILDERS[lang](d)
    d.save(dst)
    print(f"Шаблон ({lang}) сохранён: {dst}")


if __name__ == "__main__":
    main(sys.argv[1], sys.argv[2], sys.argv[3])
