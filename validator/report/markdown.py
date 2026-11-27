"""Рендер отчёта в Markdown."""
from __future__ import annotations

from pathlib import Path

from ..models import ReportData, RequirementCheck, SetIssue, critical_defects, criterion_distribution


def _esc(text: str) -> str:
    """Экранирует вертикальные черты для использования в таблицах (в одну строку)."""
    single_line = str(text).replace("\r\n", " ").replace("\r", " ")
    return " ".join(single_line.replace("|", "\\|").split())


def _quote_text(text: str) -> str:
    """Цитата в блоке с сохранением переноса строк."""
    lines = str(text).rstrip().split("\n") or [""]
    return "\n".join(f"> {line}".rstrip() for line in lines)


def _render_check(check: RequirementCheck) -> str:
    req = check.requirement
    lines = [f"### {req.report_id} · {req.doc_ref} · {req.kind}"]
    lines.append(f"*Раздел: {req.section}*")
    lines.append("")
    lines.append(_quote_text(req.text))
    lines.append("")
    lines.append(f"**Вердикт:** {check.verdict}")
    if check.summary:
        lines.append("")
        lines.append(check.summary)
    lines.append("")
    if not check.violations:
        lines.append("Нарушений не выявлено.")
        lines.append("")
        return "\n".join(lines)
    for number, violation in enumerate(check.violations, start=1):
        lines.append(
            f"**Нарушение {number}: {violation.criterion}** "
            f"({violation.standard}; серьёзность: **{violation.severity}**)"
        )
        lines.append("")
        if violation.quote:
            lines.append(_quote_text(f"Цитата: «{violation.quote}»"))
            lines.append("")
        if violation.description:
            lines.append(f"Описание: {violation.description}")
            lines.append("")
        if violation.recommendation:
            lines.append(f"Рекомендация: {violation.recommendation}")
        lines.append("")
    return "\n".join(lines)


def _render_set_issue(issue: SetIssue, index: int) -> str:
    involved = ", ".join(issue.involved) if issue.involved else "набор в целом"
    lines = [
        f"#### 4.{index}. {issue.criterion} — серьёзность: **{issue.severity}** ({issue.standard})",
        "",
        f"*Затронуто: {involved}*",
        "",
    ]
    if issue.quote:
        lines.append(_quote_text(issue.quote))
        lines.append("")
    if issue.description:
        lines.append(f"Описание: {issue.description}")
        lines.append("")
    if issue.recommendation:
        lines.append(f"Рекомендация: {issue.recommendation}")
    lines.append("")
    return "\n".join(lines)


def _render_verification(report: ReportData, subsection: int) -> list[str]:
    log = report.verification
    lines = [f"### 4.{subsection}. Самопроверка фактов", ""]
    if log.checked == 0:
        lines.append("Утверждений для самопроверки не было.")
        lines.append("")
        return lines
    lines.append(
        f"Проверено утверждений: **{log.checked}**; исключено как неподтверждённые: "
        f"**{len(log.removed)}**. Исключённые утверждения не попадают в сводку и итог."
    )
    lines.append("")
    if log.removed:
        lines.append("| Исключённое утверждение | Критерий | Было | Причина исключения |")
        lines.append("| :--- | :--- | :--- | :--- |")
        for item in log.removed:
            lines.append(
                f"| {item.source} | {_esc(item.criterion)} | {_esc(item.severity)} | "
                f"{_esc(item.description or '—')} → {_esc(item.reason)} |"
            )
        lines.append("")
    return lines


def render_markdown(report: ReportData) -> str:
    """Собирает полный текст отчёта в Markdown."""
    p = report.passport
    s = report.stats

    lines: list[str] = []
    lines.append("# Отчёт о проверке требований")
    lines.append("")
    lines.append("*Агент проверки требований — BCC-HUB x MNU FinTech Hackathon*")
    lines.append("")

    # 1. Паспорт прогона
    lines.append("## 1. Паспорт прогона")
    lines.append("")
    lines.append("| Поле | Значение |")
    lines.append("| :--- | :--- |")
    lines.append(f"| Проверяемый документ | {_esc(p.document_name)} |")
    lines.append(f"| Путь к файлу | {_esc(p.document_path)} |")
    lines.append(f"| Дата прогона | {p.run_date} |")
    lines.append(f"| Провайдер LLM | {p.provider} |")
    lines.append(f"| Модель | {p.model} |")
    lines.append(f"| Версия агента | {p.agent_version} (коммит `{p.agent_commit}`) |")
    lines.append("")

    # 2. Как агент нарезал требования
    lines.append("## 2. Как агент нарезал требования")
    lines.append("")
    lines.append("Идентификатор в отчёте — идентификатор в документе — краткая формулировка. "
                 "Если в документе номер не был присвоен, в колонке «ID в документе» стоит "
                 "указание места; полная цитата приведена в разделе 3.")
    lines.append("")
    lines.append("| ID в отчёте | ID в документе | Раздел | Краткая формулировка |")
    lines.append("| :--- | :--- | :--- | :--- |")
    for req in report.requirements:
        lines.append(
            f"| {req.report_id} | {_esc(req.doc_ref)} | {_esc(req.section)} | {_esc(req.short)} |"
        )
    lines.append("")

    # 3. Проверка каждого требования
    lines.append("## 3. Проверка каждого требования")
    lines.append("")
    for check in report.checks:
        lines.append(_render_check(check))

    # 4. Проверка набора требований
    lines.append("## 4. Проверка набора требований")
    lines.append("")
    if report.set_check.summary:
        lines.append(report.set_check.summary)
        lines.append("")
    if not report.set_check.issues:
        lines.append("Дефектов набора не выявлено.")
        lines.append("")
        verification_subsection = 1
    else:
        lines.append("### 4.1. Дефекты набора")
        lines.append("")
        for index, issue in enumerate(report.set_check.issues, start=1):
            lines.append(_render_set_issue(issue, index))
        verification_subsection = 2
    lines.extend(_render_verification(report, verification_subsection))

    # 5. Сводка
    lines.append("## 5. Сводка")
    lines.append("")
    lines.append(f"- Всего требований: **{s.total}**")
    lines.append(f"- Требований без дефектов: **{s.clean}**")
    lines.append(f"- Всего нарушений: **{s.violations_total}** "
                 f"(критично: {s.by_severity.get('критично', 0)}, "
                 f"существенно: {s.by_severity.get('существенно', 0)}, "
                 f"замечание: {s.by_severity.get('замечание', 0)})")
    lines.append("")

    lines.append("### 5.1. Критичные дефекты")
    lines.append("")
    critical_rows = critical_defects(report)
    if critical_rows:
        for rid, doc_ref, item in critical_rows:
            lines.append(f"- **{rid}** ({doc_ref}): {item.criterion} — {item.description}")
        lines.append("")
    else:
        lines.append("Критичных дефектов не выявлено.")
        lines.append("")

    lines.append("### 5.2. Распределение нарушений по критериям")
    lines.append("")
    distribution = criterion_distribution(report)
    if distribution:
        lines.append("| Критерий | Нарушений |")
        lines.append("| :--- | ---: |")
        for criterion, count in distribution:
            lines.append(f"| {criterion} | {count} |")
        lines.append("")
    else:
        lines.append("Нарушений не выявлено.")
        lines.append("")

    # 6. Итог
    lines.append("## 6. Итог")
    lines.append("")
    lines.append(f"**{report.conclusion.verdict}**")
    lines.append("")
    if report.conclusion.summary_text:
        lines.append(report.conclusion.summary_text)
        lines.append("")
    if report.conclusion.top_fixes:
        lines.append("**Что исправить в первую очередь:**")
        lines.append("")
        for number, fix in enumerate(report.conclusion.top_fixes, start=1):
            lines.append(f"{number}. {fix}")
        lines.append("")

    return "\n".join(lines)


def write_markdown(report: ReportData, path: Path) -> None:
    path.parent.mkdir(parents=True, exist_ok=True)
    path.write_text(render_markdown(report), encoding="utf-8")
