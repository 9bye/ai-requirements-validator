"""Модели данных агента проверки требований."""
from __future__ import annotations

from dataclasses import dataclass, field

# Порядок сортировки по серьёзности
SEVERITY_ORDER = {"критично": 0, "существенно": 1, "замечание": 2}


@dataclass
class Requirement:
    """Отдельное требование, выделенное агентом из документа."""

    report_id: str   # идентификатор в отчёте: Т-01
    doc_ref: str     # идентификатор/место в документе: «Ф-1», «Логика работы метода, шаг 1»
    section: str     # раздел документа, где расположено требование
    text: str        # полная формулировка (цитата)
    short: str       # краткая формулировка для таблицы нарезки
    kind: str        # тип: функциональное / нефункциональное / данных / ...


@dataclass
class Violation:
    """Нарушение критерия качества, привязанное к конкретному месту документа."""

    criterion: str        # нарушенная характеристика, напр. «Однозначность (Unambiguous)»
    standard: str         # ссылка на стандарт, напр. «ISO/IEC/IEEE 29148:2018, п. 5.2.5»
    severity: str         # критично / существенно / замечание
    quote: str            # цитата из документа, к которой привязано нарушение
    description: str      # описание дефекта с привязкой к конкретному месту
    recommendation: str   # как исправить


@dataclass
class RequirementCheck:
    """Результат проверки отдельного требования."""

    requirement: Requirement
    verdict: str                    # «дефектов не выявлено» / «выявлены дефекты» / «не проверено»
    summary: str                    # краткий вывод по требованию
    violations: list[Violation] = field(default_factory=list)


@dataclass
class SetIssue:
    """Дефект набора требований как целого (противоречия, пропуски, дубли)."""

    criterion: str
    standard: str
    severity: str
    involved: list[str] = field(default_factory=list)  # report_id затронутых требований
    quote: str = ""
    description: str = ""
    recommendation: str = ""


@dataclass
class SetCheck:
    """Результат проверки набора требований."""

    issues: list[SetIssue] = field(default_factory=list)
    summary: str = ""


@dataclass
class RemovedClaim:
    """Утверждение, исключённое самопроверкой как не подтверждённое документом."""

    source: str        # «Т-05» / «Т-03 / Т-09» / «набор»
    criterion: str
    severity: str      # изначальная серьёзность
    description: str
    reason: str        # почему не подтверждено


@dataclass
class VerificationLog:
    """Итог этапа самопроверки фактов."""

    checked: int = 0
    removed: list[RemovedClaim] = field(default_factory=list)


@dataclass
class RunPassport:
    """Паспорт прогона: название документа, дата, модель, версия агента."""

    document_name: str
    document_path: str
    run_date: str
    provider: str
    model: str
    agent_version: str
    agent_commit: str


@dataclass
class Stats:
    """Сводная статистика прогона."""

    total: int = 0
    clean: int = 0
    violations_total: int = 0
    by_severity: dict[str, int] = field(default_factory=dict)
    by_criterion: dict[str, int] = field(default_factory=dict)


@dataclass
class Conclusion:
    """Итог прогона: можно ли начинать разработку и что исправить первым."""

    verdict: str = ""
    blockers: list[str] = field(default_factory=list)
    top_fixes: list[str] = field(default_factory=list)
    summary_text: str = ""


@dataclass
class ReportData:
    """Все данные итогового отчёта."""

    passport: RunPassport
    requirements: list[Requirement]
    checks: list[RequirementCheck]
    set_check: SetCheck
    stats: Stats
    conclusion: Conclusion
    verification: VerificationLog = field(default_factory=VerificationLog)


def critical_defects(report: ReportData) -> list[tuple[str, str, Violation | SetIssue]]:
    """Единый список критичных дефектов: (ID в отчёте, ID в документе, дефект).

    Общий для Markdown- и DOCX-рендеров, чтобы списки не расходились.
    """
    rows: list[tuple[str, str, Violation | SetIssue]] = []
    for check in report.checks:
        for violation in check.violations:
            if violation.severity == "критично":
                rows.append((check.requirement.report_id,
                             check.requirement.doc_ref, violation))
    for issue in report.set_check.issues:
        if issue.severity == "критично":
            rows.append((" / ".join(issue.involved) or "набор", "—", issue))
    return rows


def criterion_distribution(report: ReportData) -> list[tuple[str, int]]:
    """Число нарушений по каждому критерию, отсортировано по убыванию."""
    counts = report.stats.by_criterion
    return sorted(counts.items(), key=lambda item: (-item[1], item[0]))
