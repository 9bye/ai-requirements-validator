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
    verdict: str                    # «дефектов не выявлено» / «выявлены дефекты»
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
