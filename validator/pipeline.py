"""Пайплайн проверки: 4 этапа.

Этап 1 — нарезка документа на отдельные требования.
Этап 2 — проверка каждого требования по ISO/IEC/IEEE 29148:2018 (п. 5.2.5)
         и IEEE Std 830-1998 (п. 4.3).
Этап 3 — проверка набора требований по ISO/IEC/IEEE 29148:2018 (п. 5.2.6)
         и IEEE Std 830-1998 (п. 4.3, наборовые характеристики).
Этап 4 — сборка отчёта (Markdown + DOCX), детерминированная по данным этапов.
"""
from __future__ import annotations

import json
import subprocess
from datetime import datetime
from pathlib import Path

from . import AGENT_NAME, AGENT_VERSION
from .criteria import (
    SEVERITY_GUIDE,
    SET_CRITERIA,
    INDIVIDUAL_CRITERIA,
    criteria_block,
    standard_for,
)
from .llm import BaseProvider, chat_json, get_provider
from .models import (
    Conclusion,
    ReportData,
    Requirement,
    RequirementCheck,
    RunPassport,
    SetCheck,
    SetIssue,
    Stats,
    SEVERITY_ORDER,
    Violation,
)
from .readers import read_document
from .report.docx_out import write_docx
from .report.markdown import write_markdown


def _log(log, message: str) -> None:
    log(message)


def agent_commit() -> str:
    """Версия агента: короткий хеш коммита репозитория либо строка VERSION."""
    try:
        result = subprocess.run(
            ["git", "rev-parse", "--short", "HEAD"],
            capture_output=True, text=True, timeout=10, check=True,
            cwd=Path(__file__).resolve().parent.parent,
        )
        return result.stdout.strip()
    except Exception:
        return "не-репозиторий (файл VERSION)"


# ----------------------------------------------------------------------------
# Этап 1. Нарезка требований
# ----------------------------------------------------------------------------

EXTRACT_SYSTEM = """Ты — старший системный аналитик. Твоя задача — выделить из документа \
требований все отдельные проверяемые требования и утверждения о поведении системы, \
которые подлежат проверке качества.

Что включать:
- Пронумерованные требования (например, Ф-1, Ф-2), пункты «Логика работы метода», \
«Особые правила», нефункциональные требования, требования к данным, к интеграции, \
к интерфейсу, строки таблиц критериев приёмки, параметры и статусы API, а также любые \
отдельные утверждения о поведении системы.
- Если один пункт склеивает несколько независимых правил — раздели их на несколько \
элементов и добавь в doc_ref суффикс «(часть N)».

Что НЕ включать:
- Организационные и оформительские поля без поведения системы (авторы, подписи, \
ссылки на инструменты, статусные поля шаблона без содержания).
- Пустые значения полей шаблона и «да / нет» чек-листы без проставленных отметок.

Правила заполнения полей:
- doc_ref — идентификатор требования, если он есть в документе (например «Ф-1», \
«Правило 1», «Статус 404»); если идентификатора нет — точное место: \
«<раздел> > <подраздел>[ > строка N]».
- section — раздел документа, где расположено требование, например \
«Часть A > Функциональные требования».
- text — полная формулировка, максимально близко к исходному тексту (цитата).
- short — краткая формулировка своими словами, не более 15 слов.
- kind — ровно один из вариантов: «функциональное», «нефункциональное», «данных», \
«интеграционное», «интерфейсное», «приемочное», «процессное».

Верни только валидный JSON без пояснений и без markdown-фенсов, вида:
{"requirements": [{"doc_ref": "...", "section": "...", "text": "...", "short": "...", "kind": "..."}]}"""


def stage_extract(provider: BaseProvider, document_text: str, log) -> list[Requirement]:
    """Этап 1: нарезка документа на требования и присвоение идентификаторов Т-01..."""
    _log(log, "[Этап 1/4] Нарезка требований...")
    payload = chat_json(provider, EXTRACT_SYSTEM,
                        f"Документ требований:\n\n{document_text}",
                        log, what="нарезка требований")

    raw_items = payload.get("requirements") if isinstance(payload, dict) else payload
    if not isinstance(raw_items, list) or not raw_items:
        raise ValueError("Этап 1: модель не вернула список требований.")

    requirements: list[Requirement] = []
    for index, item in enumerate(raw_items, start=1):
        if not isinstance(item, dict):
            continue
        text = str(item.get("text") or "").strip()
        if not text:
            continue
        requirements.append(Requirement(
            report_id=f"Т-{index:02d}",
            doc_ref=str(item.get("doc_ref") or "—").strip(),
            section=str(item.get("section") or "—").strip(),
            text=text,
            short=str(item.get("short") or text[:100]).strip(),
            kind=str(item.get("kind") or "функциональное").strip(),
        ))

    if not requirements:
        raise ValueError("Этап 1: все элементы нарезки пусты.")
    _log(log, f"    выделено требований: {len(requirements)}")
    return requirements


# ----------------------------------------------------------------------------
# Этап 2. Проверка каждого требования
# ----------------------------------------------------------------------------

CHECK_SYSTEM = f"""Ты — эксперт по инжинирингу требований и качеству спецификаций. \
Проверяешь отдельные требования по характеристикам ISO/IEC/IEEE 29148:2018 (п. 5.2.5) \
и IEEE Std 830-1998 (п. 4.3).

Характеристики отдельного требования (поле criterion заполняй строго этими названиями):
{criteria_block(INDIVIDUAL_CRITERIA)}

{SEVERITY_GUIDE}

Правила:
- Каждое нарушение обязано содержать точную цитату quote — из текста требования или из \
связанного места документа.
- description — конкретно объясняет дефект и ссылается на место (идентификатор или \
раздел); без общих фраз.
- recommendation — конкретное исправление, по возможности готовый текст формулировки.
- Противоречия между разными требованиями, дубли и пропуски набора проверяются на \
другом этапе — здесь не дублируй их, кроме случаев, когда противоречие видно внутри \
самой формулировки.
- Не изобретай нарушения. Если дефектов нет — верни пустой список violations и \
verdict «дефектов не выявлено».
- Поле report_id копируй без изменений.

Верни только валидный JSON без пояснений и без markdown-фенсов, вида:
{{"checks": [{{"report_id": "Т-01", "verdict": "выявлены дефекты" | "дефектов не выявлено", \
"summary": "1-2 предложения", "violations": [{{"criterion": "...", "severity": "...", \
"quote": "...", "description": "...", "recommendation": "..."}}]}}]}}"""


def _parse_checks(payload, expected_ids: list[str]) -> dict[str, dict]:
    """Разбирает ответ этапа 2: словарь report_id -> check."""
    checks = {}
    raw = payload.get("checks") if isinstance(payload, dict) else payload
    if isinstance(raw, list):
        for item in raw:
            if isinstance(item, dict) and str(item.get("report_id", "")).strip() in expected_ids:
                checks[str(item["report_id"]).strip()] = item
    return checks


def stage_check_requirements(provider: BaseProvider, document_text: str,
                             requirements: list[Requirement], log,
                             batch_size: int) -> list[RequirementCheck]:
    """Этап 2: проверка каждого требования (батчами для экономии вызовов)."""
    _log(log, f"[Этап 2/4] Проверка каждого требования (батчи по {batch_size})...")
    ids = [r.report_id for r in requirements]
    batches = [requirements[i:i + batch_size] for i in range(0, len(requirements), batch_size)]

    collected: dict[str, dict] = {}
    for number, batch in enumerate(batches, start=1):
        batch_reqs = [
            {"report_id": r.report_id, "doc_ref": r.doc_ref,
             "section": r.section, "kind": r.kind, "text": r.text}
            for r in batch
        ]
        user = (
            "Полный текст документа (контекст):\n\n"
            f"{document_text}\n\n"
            "Требования для проверки:\n"
            f"{json.dumps(batch_reqs, ensure_ascii=False, indent=1)}"
        )
        payload = chat_json(provider, CHECK_SYSTEM, user, log,
                            what=f"проверка требований, батч {number}")
        collected.update(_parse_checks(payload, ids))
        _log(log, f"    батч {number}/{len(batches)}: обработано {len(batch)} требований")

    # Дозапрос, если какие-то требования не получили проверки
    missing = [r for r in requirements if r.report_id not in collected]
    if missing:
        _log(log, f"    дозапрос для {len(missing)} требований без ответа...")
        retry_reqs = [
            {"report_id": r.report_id, "doc_ref": r.doc_ref,
             "section": r.section, "kind": r.kind, "text": r.text}
            for r in missing
        ]
        user = (
            "Полный текст документа (контекст):\n\n"
            f"{document_text}\n\n"
            "Проверь только эти требования:\n"
            f"{json.dumps(retry_reqs, ensure_ascii=False, indent=1)}"
        )
        try:
            payload = chat_json(provider, CHECK_SYSTEM, user, log,
                                what="дозапрос проверки требований")
            collected.update(_parse_checks(payload, [r.report_id for r in missing]))
        except Exception as exc:  # noqa: BLE001 — дозапрос опционален
            _log(log, f"    дозапрос не удался: {exc}")

    checks: list[RequirementCheck] = []
    for req in requirements:
        item = collected.get(req.report_id)
        if not item:
            checks.append(RequirementCheck(
                requirement=req, verdict="не проверено", summary="модель не вернула проверку",
                violations=[],
            ))
            continue
        violations = []
        for v in item.get("violations") or []:
            if not isinstance(v, dict):
                continue
            criterion = str(v.get("criterion") or "").strip()
            violations.append(Violation(
                criterion=criterion or "Неопределённый критерий",
                standard=standard_for(criterion),
                severity=str(v.get("severity") or "замечание").strip().lower(),
                quote=str(v.get("quote") or "").strip(),
                description=str(v.get("description") or "").strip(),
                recommendation=str(v.get("recommendation") or "").strip(),
            ))
        checks.append(RequirementCheck(
            requirement=req,
            verdict=str(item.get("verdict") or "дефектов не выявлено").strip(),
            summary=str(item.get("summary") or "").strip(),
            violations=violations,
        ))
    return checks


# ----------------------------------------------------------------------------
# Этап 3. Проверка набора требований
# ----------------------------------------------------------------------------

SET_SYSTEM = f"""Ты — эксперт по инжинирингу требований. Проверяешь набор требований как \
единое целое по характеристикам ISO/IEC/IEEE 29148:2018 (п. 5.2.6) и IEEE Std 830-1998 \
(п. 4.3).

Критерии набора (поле criterion заполняй строго этими названиями):
{criteria_block(SET_CRITERIA)}

{SEVERITY_GUIDE}

Что искать:
1. Непротиворечивость (Consistent): прямые и косвенные противоречия между требованиями. \
В involved указывай идентификаторы обоих требований, в quote — точные цитаты обеих сторон \
(через «… против …»).
2. Полнота набора (Complete): пропущенные сценарии и ветви — граничные и ошибочные \
ситуации, недостающие статусы и исключения, непокрытые цели, отсутствующие требования к \
безопасности, надёжности и производительности там, где для банковского функционала они \
очевидно необходимы.
3. Понятность (Comprehensible): терминология без определений, смешение единиц и \
обозначений, неясная структура набора, дубли и перекрытия между требованиями.
4. Возможность валидации (Able to be validated): связность критериев приёмки с \
функциональными требованиями, возможность составить план приёмки.
5. Ранжирование (Ranked): наличие у требований приоритетов/важности/стабильности.
6. Модифицируемость (Modifiable): версионирование документа, уникальная идентификация \
требований, единая нумерация.
7. Трассируемость (Traceable): прослеживается ли цепочка «цель → требования → критерии \
приёмки → интеграция».

Правила:
- Каждое нарушение — с точной цитатой и привязкой к конкретному месту (идентификатор, \
раздел, строка таблицы).
- Не изобретай нарушения; если по критерию всё в порядке — не включай его в issues.
- summary — вывод о наборе целиком в 3-5 предложениях, с конкретными ссылками на Т-xx.

Верни только валидный JSON без пояснений и без markdown-фенсов, вида:
{{"issues": [{{"criterion": "...", "severity": "...", "involved": ["Т-01", "Т-02"], \
"quote": "...", "description": "...", "recommendation": "..."}}], "summary": "..."}}"""


def stage_check_set(provider: BaseProvider, document_text: str,
                    requirements: list[Requirement], log) -> SetCheck:
    """Этап 3: проверка набора требований целиком."""
    _log(log, "[Этап 3/4] Проверка набора требований...")
    listing = [
        {"report_id": r.report_id, "doc_ref": r.doc_ref,
         "section": r.section, "kind": r.kind, "text": r.text}
        for r in requirements
    ]
    user = (
        "Полный текст документа:\n\n"
        f"{document_text}\n\n"
        "Нарезка требований (идентификаторы агента):\n"
        f"{json.dumps(listing, ensure_ascii=False, indent=1)}"
    )
    payload = chat_json(provider, SET_SYSTEM, user, log, what="проверка набора")

    issues: list[SetIssue] = []
    raw = payload.get("issues") if isinstance(payload, dict) else None
    if isinstance(raw, list):
        for item in raw:
            if not isinstance(item, dict):
                continue
            criterion = str(item.get("criterion") or "").strip()
            involved = [str(x).strip() for x in (item.get("involved") or []) if str(x).strip()]
            issues.append(SetIssue(
                criterion=criterion or "Неопределённый критерий",
                standard=standard_for(criterion),
                severity=str(item.get("severity") or "замечание").strip().lower(),
                involved=involved,
                quote=str(item.get("quote") or "").strip(),
                description=str(item.get("description") or "").strip(),
                recommendation=str(item.get("recommendation") or "").strip(),
            ))
    summary = str(payload.get("summary") or "").strip() if isinstance(payload, dict) else ""
    return SetCheck(issues=issues, summary=summary)


# ----------------------------------------------------------------------------
# Этап 4. Сборка отчёта
# ----------------------------------------------------------------------------

CONCLUSION_SYSTEM = """Ты — эксперт по инжинирингу требований. На основе статистики \
прогона и списка дефектов пишешь итоговое заключение по документу требований.

Верни только валидный JSON без пояснений, вида:
{"verdict": "одна строка", "summary_text": "4-6 предложений"}

Требования:
- verdict — выбери строго один вариант и коротко обоснуй в той же строке: \
«Разработку и тестирование можно начинать — ...» / «Разработку можно начинать после \
устранения дефектов — ...» / «Разработку и тестирование нельзя начинать до устранения \
критичных дефектов — ...».
- summary_text — 4-6 предложений с конкретными ссылками на идентификаторы требований \
(Т-xx, Ф-1 и т.п.); назови 2-3 самых опасных дефекта и в каком порядке их чинить; \
без общих фраз и без повторения цифр сводки подряд."""


def _compute_stats(requirements, checks, set_check) -> Stats:
    by_severity: dict[str, int] = {"критично": 0, "существенно": 0, "замечание": 0}
    by_criterion: dict[str, int] = {}
    clean = 0
    total_violations = 0
    for check in checks:
        if not check.violations:
            clean += 1
        for violation in check.violations:
            total_violations += 1
            by_severity[violation.severity] = by_severity.get(violation.severity, 0) + 1
            by_criterion[violation.criterion] = by_criterion.get(violation.criterion, 0) + 1
    for issue in set_check.issues:
        total_violations += 1
        by_severity[issue.severity] = by_severity.get(issue.severity, 0) + 1
        by_criterion[issue.criterion] = by_criterion.get(issue.criterion, 0) + 1
    return Stats(
        total=len(requirements),
        clean=clean,
        violations_total=total_violations,
        by_severity=by_severity,
        by_criterion=by_criterion,
    )


def _collect_defects(checks, set_check) -> list[tuple[str, str, str, str, str]]:
    """Плоский список дефектов: (report_id, criterion, severity, quote, recommendation)."""
    rows: list[tuple[str, str, str, str, str]] = []
    for check in checks:
        for violation in check.violations:
            rows.append((
                check.requirement.report_id, violation.criterion,
                violation.severity, violation.quote or check.requirement.text[:120],
                violation.recommendation,
            ))
    for issue in set_check.issues:
        involved = ", ".join(issue.involved) if issue.involved else "набор"
        rows.append((involved, issue.criterion, issue.severity, issue.quote,
                     issue.recommendation))
    return rows


def stage_assemble(passport: RunPassport, requirements, checks, set_check, provider, log) -> ReportData:
    """Этап 4: сводка, детерминированные итоговые списки и прозаическое заключение модели."""
    _log(log, "[Этап 4/4] Сборка отчёта...")
    stats = _compute_stats(requirements, checks, set_check)
    defects = _collect_defects(checks, set_check)
    critical = [d for d in defects if d[2] == "критично"]

    blockers = [
        f"{rid}: {criterion} — «{quote[:140]}»"
        for rid, criterion, _sev, quote, _rec in critical
    ]
    essential = [d for d in defects if d[2] == "существенно"]

    ordered = sorted(
        defects,
        key=lambda d: (SEVERITY_ORDER.get(d[2], 3), d[0]),
    )
    top_fixes = []
    for rid, criterion, _sev, _quote, recommendation in ordered[:5]:
        rec = recommendation or "переформулировать требование"
        top_fixes.append(f"{rid}, {criterion} — {rec}")

    # Прозаическое заключение — последний вызов модели.
    stats_json = {
        "total": stats.total,
        "clean": stats.clean,
        "violations_total": stats.violations_total,
        "by_severity": stats.by_severity,
    }
    critical_json = [
        {"id": rid, "criterion": criterion, "quote": quote}
        for rid, criterion, _sev, quote, _rec in critical[:10]
    ]
    user = (
        f"Документ: {passport.document_name}\n"
        f"Статистика: {json.dumps(stats_json, ensure_ascii=False)}\n"
        "Критичные дефекты: "
        f"{json.dumps(critical_json, ensure_ascii=False)}"
    )
    try:
        payload = chat_json(provider, CONCLUSION_SYSTEM, user, log, what="заключение")
        verdict = str(payload.get("verdict") or "").strip()
        summary_text = str(payload.get("summary_text") or "").strip()
    except Exception as exc:  # noqa: BLE001 — заключение опционально
        _log(log, f"    заключение модели не получено ({exc}); вердикт вычислен детерминированно")
        verdict, summary_text = "", ""

    if not verdict:
        if critical:
            verdict = ("Разработку и тестирование нельзя начинать до устранения "
                       f"критичных дефектов — в наборе {len(critical)} критичных нарушений.")
        elif essential:
            verdict = ("Разработку можно начинать после устранения дефектов — "
                       f"критичных нарушений нет, но есть {len(essential)} существенных.")
        else:
            verdict = "Разработку и тестирование можно начинать — критичных и существенных дефектов не выявлено."
    if not summary_text:
        summary_text = ("Детерминированное заключение: см. сводку и список критичных "
                        "дефектов в разделе 5; порядок исправлений — в списке выше.")

    conclusion = Conclusion(
        verdict=verdict, blockers=blockers, top_fixes=top_fixes, summary_text=summary_text,
    )
    return ReportData(
        passport=passport, requirements=requirements, checks=checks,
        set_check=set_check, stats=stats, conclusion=conclusion,
    )


# ----------------------------------------------------------------------------
# Полный прогон
# ----------------------------------------------------------------------------

def run_validation(input_path: Path, report_md_path: Path, config, log) -> ReportData:
    """Полный прогон: чтение документа → 4 этапа → отчёт Markdown + DOCX."""
    document_text, document_name = read_document(input_path)
    _log(log, f"Документ прочитан: {document_name} ({len(document_text)} символов)")

    provider = get_provider(config)
    _log(log, f"Провайдер: {provider.name}; модель: {config.model}")

    requirements = stage_extract(provider, document_text, log)
    checks = stage_check_requirements(provider, document_text, requirements, log,
                                      config.batch_size)
    set_check = stage_check_set(provider, document_text, requirements, log)

    passport = RunPassport(
        document_name=document_name,
        document_path=str(input_path),
        run_date=datetime.now().strftime("%Y-%m-%d %H:%M"),
        provider=provider.name,
        model=provider.actual_model or config.model,
        agent_version=AGENT_VERSION,
        agent_commit=agent_commit(),
    )

    report = stage_assemble(passport, requirements, checks, set_check, provider, log)

    report_md_path.parent.mkdir(parents=True, exist_ok=True)
    write_markdown(report, report_md_path)
    _log(log, f"Отчёт (Markdown) записан: {report_md_path}")

    docx_path = report_md_path.with_suffix(".docx")
    write_docx(report, docx_path)
    _log(log, f"Отчёт (DOCX) записан: {docx_path}")

    _log(log, (
        f"Готово. Требований: {report.stats.total}; нарушений: "
        f"{report.stats.violations_total} "
        f"(критично {report.stats.by_severity.get('критично', 0)}, "
        f"существенно {report.stats.by_severity.get('существенно', 0)}, "
        f"замечание {report.stats.by_severity.get('замечание', 0)})."
    ))
    return report
