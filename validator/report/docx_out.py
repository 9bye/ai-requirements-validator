"""Рендер отчёта в DOCX через python-docx.

Формат: A4, Times New Roman 11 pt, межстрочный интервал 1,3, таблицы с
фиксированной сеткой колонок (tblLayout fixed + tblGrid), повтором шапки,
нумерацией страниц в нижнем колонтитуле.
"""
from __future__ import annotations

import re
from pathlib import Path

from docx import Document
from docx.enum.table import WD_TABLE_ALIGNMENT
from docx.enum.text import WD_ALIGN_PARAGRAPH, WD_BREAK
from docx.oxml import OxmlElement
from docx.oxml.ns import qn
from docx.shared import Cm, Pt, RGBColor

from ..models import ReportData, critical_defects, criterion_distribution

BODY_FONT = "Times New Roman"
COLOR_TEXT = RGBColor(0x1A, 0x1A, 0x1A)
COLOR_MUTED = RGBColor(0x55, 0x55, 0x55)
COLOR_ACCENT = RGBColor(0x1F, 0x3A, 0x5F)
COLOR_CRITICAL = RGBColor(0xB0, 0x22, 0x22)
COLOR_HEADER_FILL = "EDF1F7"

SEVERITY_COLORS = {
    "критично": COLOR_CRITICAL,
    "существенно": RGBColor(0xB2, 0x6B, 0x00),
    "замечание": COLOR_MUTED,
}

_FENCE_RE = re.compile(r"^\s*```+\S*\s*$")


def _clean(text: str) -> str:
    """Убирает markdown-фенсы и лишние пустые строки из текста модели."""
    lines = [line for line in str(text).split("\n") if not _FENCE_RE.match(line)]
    cleaned = "\n".join(lines)
    cleaned = re.sub(r"\n{3,}", "\n\n", cleaned)
    return cleaned.strip()


def _set_run(run, size=11, bold=False, italic=False, color=None) -> None:
    run.font.name = BODY_FONT
    run.font.size = Pt(size)
    run.font.bold = bold
    run.font.italic = italic
    run.font.color.rgb = color or COLOR_TEXT
    rPr = run._r.get_or_add_rPr()
    rFonts = rPr.find(qn("w:rFonts"))
    if rFonts is None:
        rFonts = OxmlElement("w:rFonts")
        rPr.insert(0, rFonts)
    for attr in ("w:ascii", "w:hAnsi", "w:cs"):
        rFonts.set(qn(attr), BODY_FONT)


def _para(doc, text="", align=WD_ALIGN_PARAGRAPH.JUSTIFY, size=11, bold=False,
          italic=False, color=None, space_after=6, space_before=0, indent=None):
    p = doc.add_paragraph()
    p.alignment = align
    p.paragraph_format.space_after = Pt(space_after)
    p.paragraph_format.space_before = Pt(space_before)
    p.paragraph_format.line_spacing = 1.3
    if indent is not None:
        p.paragraph_format.left_indent = Cm(indent)
    if text:
        run = p.add_run(str(text))
        _set_run(run, size=size, bold=bold, italic=italic, color=color)
    return p


def _heading(doc, text, level=1) -> None:
    sizes = {1: 16, 2: 13.5, 3: 12}
    p = doc.add_paragraph()
    p.paragraph_format.space_before = Pt(14 if level == 1 else 10)
    p.paragraph_format.space_after = Pt(6)
    p.paragraph_format.line_spacing = 1.3
    p.paragraph_format.keep_with_next = True
    run = p.add_run(text)
    _set_run(run, size=sizes.get(level, 12), bold=True, color=COLOR_ACCENT)
    pPr = p._p.get_or_add_pPr()
    pStyle = OxmlElement("w:pStyle")
    pStyle.set(qn("w:val"), f"Heading{level}")
    # По схеме OOXML pStyle обязан быть первым дочерним элементом pPr.
    pPr.insert(0, pStyle)


def _quote(doc, text) -> None:
    """Цитата с левой чертой; переносы строк сохраняются внутри одного абзаца."""
    cleaned = _clean(text)
    p = doc.add_paragraph()
    p.alignment = WD_ALIGN_PARAGRAPH.LEFT
    p.paragraph_format.space_after = Pt(6)
    p.paragraph_format.line_spacing = 1.3
    p.paragraph_format.left_indent = Cm(0.6)
    pPr = p._p.get_or_add_pPr()
    pBdr = OxmlElement("w:pBdr")
    left = OxmlElement("w:left")
    left.set(qn("w:val"), "single")
    left.set(qn("w:sz"), "12")
    left.set(qn("w:color"), "BBBBBB")
    left.set(qn("w:space"), "8")
    pBdr.append(left)
    pPr.append(pBdr)

    lines = cleaned.split("\n") if cleaned else [""]
    for index, line in enumerate(lines):
        run = p.add_run(f"«{line}»" if len(lines) == 1 else line)
        _set_run(run, italic=True, color=COLOR_MUTED)
        if index < len(lines) - 1:
            run.add_break(WD_BREAK.LINE)


def _shade(cell, fill: str) -> None:
    tcPr = cell._tc.get_or_add_tcPr()
    shd = OxmlElement("w:shd")
    shd.set(qn("w:val"), "clear")
    shd.set(qn("w:fill"), fill)
    tcPr.append(shd)


def _insert_in_tbl_pr(tblPr, element) -> None:
    """Вставляет элемент в tblPr до w:tblLook (сохраняет порядок схемы OOXML)."""
    look = tblPr.find(qn("w:tblLook"))
    if look is not None:
        tblPr.insert(list(tblPr).index(look), element)
    else:
        tblPr.append(element)


def _table_setup(table, widths_cm, header_bold=True) -> None:
    """Фиксированная раскладка: tblLayout fixed, tblGrid и ширины ячеек согласованы."""
    table.alignment = WD_TABLE_ALIGNMENT.CENTER
    table.autofit = False  # python-docx ставит <w:tblLayout w:type="fixed"/>

    tbl = table._tbl
    tblPr = tbl.tblPr
    margins = OxmlElement("w:tblCellMar")
    for tag, value in (("w:top", 60), ("w:start", 100), ("w:bottom", 60), ("w:end", 100)):
        el = OxmlElement(tag)
        el.set(qn("w:w"), str(value))
        el.set(qn("w:type"), "dxa")
        margins.append(el)
    _insert_in_tbl_pr(tblPr, margins)

    # Общая ширина таблицы и сетка колонок — без них LibreOffice рвёт короткие ID.
    total_twips = int(sum(Cm(w).twips for w in widths_cm))
    tblW = tblPr.find(qn("w:tblW"))
    if tblW is None:
        tblW = OxmlElement("w:tblW")
        tblPr.insert(0, tblW)
    tblW.set(qn("w:type"), "dxa")
    tblW.set(qn("w:w"), str(total_twips))

    grid = tbl.find(qn("w:tblGrid"))
    if grid is not None:
        for index, col in enumerate(grid.findall(qn("w:gridCol"))):
            if index < len(widths_cm):
                col.set(qn("w:w"), str(int(Cm(widths_cm[index]).twips)))

    for row in table.rows:
        trPr = row._tr.get_or_add_trPr()
        cant = OxmlElement("w:cantSplit")
        trPr.append(cant)
        for index, cell in enumerate(row.cells):
            if index < len(widths_cm):
                cell.width = Cm(widths_cm[index])
    if header_bold:
        header = table.rows[0]
        trPr = header._tr.get_or_add_trPr()
        tblHeader = OxmlElement("w:tblHeader")
        tblHeader.set(qn("w:val"), "true")
        trPr.append(tblHeader)
        for cell in header.cells:
            _shade(cell, COLOR_HEADER_FILL)


def _cell_text(cell, text, size=9.5, bold=False, color=None) -> None:
    cell.paragraphs[0].text = ""
    p = cell.paragraphs[0]
    p.alignment = WD_ALIGN_PARAGRAPH.LEFT
    p.paragraph_format.line_spacing = 1.15
    p.paragraph_format.space_after = Pt(0)
    run = p.add_run(_clean(text))
    _set_run(run, size=size, bold=bold, color=color)


def _add_page_number(doc) -> None:
    footer = doc.sections[0].footer
    p = footer.paragraphs[0]
    p.alignment = WD_ALIGN_PARAGRAPH.CENTER
    fld = OxmlElement("w:fldSimple")
    fld.set(qn("w:instr"), r"PAGE \* MERGEFORMAT")
    run = OxmlElement("w:r")
    rPr = OxmlElement("w:rPr")
    rFonts = OxmlElement("w:rFonts")
    for attr in ("w:ascii", "w:hAnsi", "w:cs"):
        rFonts.set(qn(attr), BODY_FONT)
    sz = OxmlElement("w:sz")
    sz.set(qn("w:val"), "18")  # 9 pt
    rPr.append(rFonts)
    rPr.append(sz)
    run.append(rPr)
    text = OxmlElement("w:t")
    text.text = "1"
    run.append(text)
    fld.append(run)
    p._p.append(fld)


def _severity_run(p, severity: str) -> None:
    run = p.add_run(severity)
    _set_run(run, size=11, bold=True, color=SEVERITY_COLORS.get(severity, COLOR_TEXT))


def _render_check_docx(doc, check) -> None:
    req = check.requirement
    _heading(doc, f"{req.report_id} · {req.doc_ref} · {req.kind}", level=3)
    _para(doc, f"Раздел: {req.section}", align=WD_ALIGN_PARAGRAPH.LEFT, size=9.5,
          italic=True, color=COLOR_MUTED, space_after=4)
    _quote(doc, req.text)

    if check.verdict == "не проверено":
        verdict_color = COLOR_MUTED
    elif check.violations:
        verdict_color = COLOR_CRITICAL
    else:
        verdict_color = COLOR_TEXT
    p = _para(doc, "Вердикт: ", align=WD_ALIGN_PARAGRAPH.LEFT, space_after=4)
    verdict_run = p.add_run(check.verdict)
    _set_run(verdict_run, bold=True, color=verdict_color)
    if check.summary:
        _para(doc, check.summary)

    if not check.violations:
        _para(doc, "Нарушений не выявлено.", color=COLOR_MUTED)
        return
    for number, violation in enumerate(check.violations, start=1):
        p = _para(doc, f"Нарушение {number}: {violation.criterion} — ",
                  align=WD_ALIGN_PARAGRAPH.LEFT, bold=False, space_before=6, space_after=2)
        _severity_run(p, violation.severity)
        standard_run = p.add_run(f"  ({violation.standard})")
        _set_run(standard_run, size=9.5, color=COLOR_MUTED)
        if violation.quote:
            _quote(doc, violation.quote)
        if violation.description:
            _para(doc, f"Описание: {violation.description}")
        if violation.recommendation:
            _para(doc, f"Рекомендация: {violation.recommendation}")


def _render_set_issue_docx(doc, issue, index: int) -> None:
    involved = ", ".join(issue.involved) if issue.involved else "набор в целом"
    _heading(doc, f"4.{index} {issue.criterion}", level=3)
    p = _para(doc, "Серьёзность: ", align=WD_ALIGN_PARAGRAPH.LEFT, space_after=2)
    _severity_run(p, issue.severity)
    run = p.add_run(f"   ({issue.standard}; затронуто: {involved})")
    _set_run(run, size=9.5, italic=True, color=COLOR_MUTED)
    if issue.quote:
        _quote(doc, issue.quote)
    if issue.description:
        _para(doc, f"Описание: {issue.description}")
    if issue.recommendation:
        _para(doc, f"Рекомендация: {issue.recommendation}")


def _render_verification_docx(doc, report: ReportData, subsection: int) -> None:
    log = report.verification
    _heading(doc, f"4.{subsection} Самопроверка фактов", level=3)
    if log.checked == 0:
        _para(doc, "Утверждений для самопроверки не было.", color=COLOR_MUTED)
        return
    _para(doc,
          f"Проверено утверждений: {log.checked}; исключено как неподтверждённые: "
          f"{len(log.removed)}. Исключённые утверждения не попадают в сводку и итог.")
    if not log.removed:
        return
    table = doc.add_table(rows=len(log.removed) + 1, cols=4)
    table.style = "Table Grid"
    for index, header in enumerate((
            "Исключённое утверждение", "Критерий", "Было", "Причина исключения")):
        _cell_text(table.rows[0].cells[index], header, bold=True)
    for index, item in enumerate(log.removed, start=1):
        _cell_text(table.rows[index].cells[0], item.source)
        _cell_text(table.rows[index].cells[1], item.criterion)
        _cell_text(table.rows[index].cells[2], item.severity)
        _cell_text(table.rows[index].cells[3],
                   f"{item.description or '—'} → {item.reason}")
    _table_setup(table, [3.2, 4.6, 2.0, 7.7])


def render_docx(report: ReportData) -> Document:
    """Собирает DOCX-документ отчёта."""
    doc = Document()

    section = doc.sections[0]
    section.page_width = Cm(21.0)   # A4: 21 × 29,7 см
    section.page_height = Cm(29.7)
    section.top_margin = Cm(2)
    section.bottom_margin = Cm(2)
    section.left_margin = Cm(2)
    section.right_margin = Cm(1.5)
    _add_page_number(doc)

    # Шрифтовые настройки стиля Normal
    normal = doc.styles["Normal"]
    normal.font.name = BODY_FONT
    normal.font.size = Pt(11)
    normal.font.color.rgb = COLOR_TEXT

    # Титульный блок
    _para(doc, "Отчёт о проверке требований", align=WD_ALIGN_PARAGRAPH.CENTER,
          size=18, bold=True, color=COLOR_ACCENT, space_after=4)
    _para(doc, "Агент проверки требований — BCC-HUB x MNU FinTech Hackathon",
          align=WD_ALIGN_PARAGRAPH.CENTER, size=10.5, italic=True, color=COLOR_MUTED,
          space_after=14)

    p = doc.add_paragraph()
    p.paragraph_format.space_after = Pt(10)
    pPr = p._p.get_or_add_pPr()
    pBdr = OxmlElement("w:pBdr")
    bottom = OxmlElement("w:bottom")
    bottom.set(qn("w:val"), "single")
    bottom.set(qn("w:sz"), "8")
    bottom.set(qn("w:color"), "1F3A5F")
    bottom.set(qn("w:space"), "4")
    pBdr.append(bottom)
    pPr.append(pBdr)

    # 1. Паспорт прогона
    _heading(doc, "1. Паспорт прогона", level=2)
    p_ = report.passport
    passport_rows = [
        ("Проверяемый документ", p_.document_name),
        ("Путь к файлу", p_.document_path),
        ("Дата прогона", p_.run_date),
        ("Провайдер LLM", p_.provider),
        ("Модель", p_.model),
        ("Версия агента", f"{p_.agent_version} (коммит {p_.agent_commit})"),
    ]
    table = doc.add_table(rows=len(passport_rows) + 1, cols=2)
    table.style = "Table Grid"
    _cell_text(table.rows[0].cells[0], "Поле", bold=True)
    _cell_text(table.rows[0].cells[1], "Значение", bold=True)
    for index, (key, value) in enumerate(passport_rows, start=1):
        _cell_text(table.rows[index].cells[0], key)
        _cell_text(table.rows[index].cells[1], value)
    _table_setup(table, [5.0, 12.5])

    # 2. Как агент нарезал требования
    _heading(doc, "2. Как агент нарезал требования", level=2)
    _para(doc,
          "Идентификатор в отчёте — идентификатор в документе — краткая формулировка. "
          "Если в документе номер не был присвоен, в колонке «ID в документе» стоит "
          "указание места; полная цитата приведена в разделе 3.",
          space_after=8)
    table = doc.add_table(rows=len(report.requirements) + 1, cols=4)
    table.style = "Table Grid"
    headers = ("ID в отчёте", "ID в документе", "Раздел", "Краткая формулировка")
    for index, header in enumerate(headers):
        _cell_text(table.rows[0].cells[index], header, bold=True)
    for index, req in enumerate(report.requirements, start=1):
        row = table.rows[index]
        _cell_text(row.cells[0], req.report_id)
        _cell_text(row.cells[1], req.doc_ref)
        _cell_text(row.cells[2], req.section)
        _cell_text(row.cells[3], req.short)
    _table_setup(table, [2.4, 3.4, 4.4, 7.3])

    # 3. Проверка каждого требования
    _heading(doc, "3. Проверка каждого требования", level=2)
    for check in report.checks:
        _render_check_docx(doc, check)

    # 4. Проверка набора требований
    _heading(doc, "4. Проверка набора требований", level=2)
    if report.set_check.summary:
        _para(doc, report.set_check.summary)
    if report.set_check.issues:
        _para(doc, "Дефекты набора:", bold=True, align=WD_ALIGN_PARAGRAPH.LEFT,
              space_before=6)
        for index, issue in enumerate(report.set_check.issues, start=1):
            _render_set_issue_docx(doc, issue, index)
        _render_verification_docx(doc, report, len(report.set_check.issues) + 1)
    else:
        _para(doc, "Дефектов набора не выявлено.", color=COLOR_MUTED)
        _render_verification_docx(doc, report, 1)

    # 5. Сводка
    _heading(doc, "5. Сводка", level=2)
    s = report.stats
    for text in (
        f"Всего требований: {s.total}",
        f"Требований без дефектов: {s.clean}",
        f"Всего нарушений: {s.violations_total} "
        f"(критично: {s.by_severity.get('критично', 0)}, "
        f"существенно: {s.by_severity.get('существенно', 0)}, "
        f"замечание: {s.by_severity.get('замечание', 0)})",
    ):
        p = _para(doc, "•  " + text, align=WD_ALIGN_PARAGRAPH.LEFT)
        p.paragraph_format.left_indent = Cm(0.5)

    critical_rows = critical_defects(report)
    if critical_rows:
        _para(doc, "Критичные дефекты:", bold=True, align=WD_ALIGN_PARAGRAPH.LEFT,
              space_before=8)
        for rid, doc_ref, item in critical_rows:
            _para(doc, f"•  {rid} ({doc_ref}): {item.criterion} — {item.description}",
                  align=WD_ALIGN_PARAGRAPH.LEFT, indent=0.5,
                  color=SEVERITY_COLORS["критично"])
    else:
        _para(doc, "Критичных дефектов не выявлено.", color=COLOR_MUTED)

    distribution = criterion_distribution(report)
    if distribution:
        _para(doc, "Распределение нарушений по критериям:", bold=True,
              align=WD_ALIGN_PARAGRAPH.LEFT, space_before=8)
        table = doc.add_table(rows=len(distribution) + 1, cols=2)
        table.style = "Table Grid"
        _cell_text(table.rows[0].cells[0], "Критерий", bold=True)
        _cell_text(table.rows[0].cells[1], "Нарушений", bold=True)
        for index, (criterion, count) in enumerate(distribution, start=1):
            _cell_text(table.rows[index].cells[0], criterion)
            _cell_text(table.rows[index].cells[1], str(count))
        _table_setup(table, [13.0, 4.5])

    # 6. Итог
    _heading(doc, "6. Итог", level=2)
    if report.conclusion.verdict:
        _para(doc, report.conclusion.verdict, align=WD_ALIGN_PARAGRAPH.LEFT,
              bold=True, size=12)
    if report.conclusion.summary_text:
        _para(doc, report.conclusion.summary_text)
    if report.conclusion.top_fixes:
        _para(doc, "Что исправить в первую очередь:", bold=True,
              align=WD_ALIGN_PARAGRAPH.LEFT, space_before=8)
        for number, fix in enumerate(report.conclusion.top_fixes, start=1):
            _para(doc, f"{number}. {fix}", align=WD_ALIGN_PARAGRAPH.LEFT, indent=0.5)

    return doc


def write_docx(report: ReportData, path: Path) -> None:
    path.parent.mkdir(parents=True, exist_ok=True)
    render_docx(report).save(str(path))
