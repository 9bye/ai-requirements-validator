"""Пайплайн проверки: 5 этапов.

Этап 1 — нарезка документа на отдельные требования (весь документ, статусы API
         вместе с их JSON-примерами, заглушки не выбрасываются).
Этап 2 — проверка каждого требования по ISO/IEC/IEEE 29148:2018 (п. 5.2.5)
         и IEEE Std 830-1998 (п. 4.3).
Этап 3 — проверка набора требований по ISO/IEC/IEEE 29148:2018 (п. 5.2.6)
         и IEEE Std 830-1998 (п. 4.3, наборовые характеристики) с чек-листом
         контрактов REST API и кросс-документной полноты.
Этап 4 — самопроверка фактов (детерминированная): рекомендация не должна дословно
         дублировать документ, типы данных не объявляются ложными дефектами,
         «отсутствующие» атрибуты параметров должны реально отсутствовать в таблицах;
         неподтверждённые утверждения исключаются из отчёта.
Этап 5 — сборка отчёта (Markdown + DOCX), детерминированная по данным этапов.
"""
from __future__ import annotations

import json
import os
import re
import subprocess
from datetime import datetime
from pathlib import Path

from . import AGENT_VERSION
from .criteria import (
    SET_CRITERIA,
    INDIVIDUAL_CRITERIA,
    canonical_criterion,
    criteria_block,
    normalize_severity,
    remap_scope,
    standard_for,
)
from .llm import BaseProvider, LLMCache, chat_json, get_provider
from .models import (
    Conclusion,
    RemovedClaim,
    ReportData,
    Requirement,
    RequirementCheck,
    RunPassport,
    SEVERITY_ORDER,
    SetCheck,
    SetIssue,
    Stats,
    VerificationLog,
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


def _display_path(path: Path) -> str:
    """Путь для паспорта: относительный, если файл внутри рабочей папки."""
    try:
        cwd = Path.cwd().resolve()
        resolved = path.resolve()
        rel = os.path.relpath(resolved, cwd)
        if not rel.startswith(".."):
            return Path(rel).as_posix()
        return str(resolved)
    except Exception:
        return str(path)


# ----------------------------------------------------------------------------
# Этап 1. Нарезка требований
# ----------------------------------------------------------------------------

EXTRACT_SYSTEM = """Ты — старший системный аналитик. Разбери весь документ по порядку на отдельные проверяемые требования и утверждения о поведении системы.

- Извлекай требования из абзацев, пунктов списков, строк таблиц, описаний процессов и интерфейсов, критериев приёмки и примеров. Сохраняй условия, действие и ожидаемый результат, которые вместе образуют одно правило.
- Если спецификация описывает интеграционные или API-методы, извлекай заданные метаданные каждого метода: HTTP-метод, URL или путь, способ авторизации, форматы запроса и ответа. Включай параметры, правила обработки и ветви ошибок. Сохраняй связь каждого элемента с исходным методом через расположение в документе.
- Включай каждую содержательную строку таблицы со всеми относящимися к ней значениями. Сохраняй код ответа вместе с его описанием и относящимися к нему примерами целиком.
- Разделяй независимые правила одного пункта и добавляй к doc_ref суффикс «(часть N)». Фиксируй содержательные заглушки одним элементом на раздел. Пропускай служебные поля оформления и согласования.
- В text цитируй исходную формулировку дословно, включая очевидные опечатки, повторяющиеся номера и коды, расходящиеся с описанием. Сохраняй исходные номера и коды без исправлений.
- В doc_ref указывай исходный идентификатор либо точное место в документе. В section указывай путь к разделу. В short дай краткую формулировку своими словами, до 15 слов.
- В kind используй одно из значений: «функциональное», «нефункциональное», «данных», «интеграционное», «интерфейсное», «приемочное», «процессное», «api».

Верни только валидный JSON без пояснений и Markdown-ограждений:
{"requirements": [{"doc_ref": "...", "section": "...", "text": "...", "short": "...", "kind": "..."}]}"""


def stage_extract(provider: BaseProvider, document_text: str, log,
                  cache: LLMCache | None = None) -> list[Requirement]:
    """Этап 1: нарезка документа на требования и присвоение идентификаторов Т-01..."""
    _log(log, "[Этап 1/5] Нарезка требований...")
    user = f"Документ требований:\n\n{document_text}"
    payload = chat_json(provider, EXTRACT_SYSTEM, user, log,
                        what="нарезка требований", cache=cache)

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

CHECK_SYSTEM = f"""Ты — эксперт по инжинирингу требований. Проверяй отдельные требования по ISO/IEC/IEEE 29148:2018 (п. 5.2.5) и IEEE Std 830-1998 (п. 4.3).

В поле criterion используй только названия из списка:
{criteria_block(INDIVIDUAL_CRITERIA)}

- Читай требование в контексте всего документа. Пробела полноты нет, если применимая деталь явно задана в соседнем пункте, таблице того же раздела или другом связанном месте.
- Учитывай уровень детализации. От бизнес-требования не требуй типов колонок БД, формата идентификаторов или уровня логирования. Для технической спецификации проверяй детали, необходимые для реализации или проверки описанного контракта.
- Стандартный технический тип данных сам по себе не дефект. Оценивай его пригодность для заданного диапазона и назначения. Географическое название часового пояса задаёт правила времени и само по себе не ограничивает географию работы сервиса.
- Стандартные коды ошибок и технические пункты не нарушают «Необходимость (Necessary)» из-за нехватки деталей формата ответа. Фиксируй конкретный пробел по применимому критерию, если он влияет на реализацию или проверку.
- Опирайся на текст документа. Не выводи из собственных предположений значения, смещения часовых поясов или названия внешних сервисов. Проверку конфликтов между отдельными пунктами оставь этапу проверки набора.
- В quote приводи дословную цитату, при необходимости сокращая её многоточием. В description объясняй влияние дефекта. В recommendation предлагай конкретное исправление и убедись, что нужного уточнения ещё нет в документе.

В severity используй строго одно значение:
- «критично» — только реальный блокер разработки или тестирования из-за внутреннего противоречия, невыполнимого условия, сломанного контракта либо опечатки в коде или формуле, которая меняет смысл.
- «существенно» — двусмысленность или пробел, из-за которого два разработчика могут реализовать требование по-разному.
- «замечание» — мелкое уточнение или оформление, которое не влияет на реализацию или проверку.

Если требование в контексте понятно, проверяемо и дефектов нет, верни пустой список violations. Скопируй report_id без изменений. В verdict используй «выявлены дефекты» или «дефектов не выявлено» по наличию нарушений.

Верни только валидный JSON без пояснений и Markdown-ограждений:
{{"checks": [{{"report_id": "...", "verdict": "...", "summary": "...", "violations": [{{"criterion": "...", "severity": "...", "quote": "...", "description": "...", "recommendation": "..."}}]}}]}}"""


def _parse_checks(payload, expected_ids: list[str]) -> dict[str, dict]:
    """Разбирает ответ этапа 2: словарь report_id -> check."""
    checks = {}
    raw = payload.get("checks") if isinstance(payload, dict) else payload
    if isinstance(raw, list):
        for item in raw:
            if isinstance(item, dict) and str(item.get("report_id", "")).strip() in expected_ids:
                checks[str(item["report_id"]).strip()] = item
    return checks


def _make_violation(raw_violation: dict) -> Violation:
    """Собирает Violation с канонизацией критерия и нормализацией серьёзности."""
    criterion_raw = str(raw_violation.get("criterion") or "").strip()
    criterion = remap_scope(canonical_criterion(criterion_raw, prefer="individual"),
                            "individual")
    if not criterion:
        criterion = "Неопределённый критерий"
    return Violation(
        criterion=criterion,
        standard=standard_for(criterion, scope="individual"),
        severity=normalize_severity(str(raw_violation.get("severity") or "")),
        quote=str(raw_violation.get("quote") or "").strip(),
        description=str(raw_violation.get("description") or "").strip(),
        recommendation=str(raw_violation.get("recommendation") or "").strip(),
    )


def _sync_verdict(check: RequirementCheck) -> None:
    """Вердикт синхронизируется с фактом нарушений детерминированно."""
    check.verdict = "выявлены дефекты" if check.violations else "дефектов не выявлено"


def stage_check_requirements(provider: BaseProvider, document_text: str,
                             requirements: list[Requirement], log,
                             batch_size: int,
                             cache: LLMCache | None = None) -> list[RequirementCheck]:
    """Этап 2: проверка каждого требования (батчами для экономии вызовов)."""
    _log(log, f"[Этап 2/5] Проверка каждого требования (батчи по {batch_size})...")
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
                            what=f"проверка требований, батч {number}", cache=cache)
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
                                what="дозапрос проверки требований", cache=cache)
            collected.update(_parse_checks(payload, [r.report_id for r in missing]))
        except Exception as exc:  # noqa: BLE001 — дозапрос опционален
            _log(log, f"    дозапрос не удался: {exc}")

    checks: list[RequirementCheck] = []
    for req in requirements:
        item = collected.get(req.report_id)
        if not item:
            item = {"summary": "модель не вернула проверку"}
        violations = [_make_violation(v) for v in (item.get("violations") or [])
                      if isinstance(v, dict)]
        check = RequirementCheck(
            requirement=req,
            verdict="",
            summary=str(item.get("summary") or "").strip(),
            violations=violations,
        )
        _sync_verdict(check)
        checks.append(check)
    return checks


# ----------------------------------------------------------------------------
# Этап 3. Проверка набора требований
# ----------------------------------------------------------------------------

SET_SYSTEM = f"""Ты — эксперт по инжинирингу требований. Проверяй согласованность и полноту набора по ISO/IEC/IEEE 29148:2018 (п. 5.2.6) и IEEE Std 830-1998 (п. 4.3).

В поле criterion используй только названия из списка:
{criteria_block(SET_CRITERIA)}

Пройди все применимые перекрёстные проверки:
1. Сопоставь бизнес-правила с критериями приёмки и примерами. Сверь даты, границы, формулы, счётчики и ожидаемые результаты.
2. Сопоставь бизнес-правила между собой. Проверь переходы состояний, повторные срабатывания, сброс и сохранение накопленных значений, откаты и отмены операций.
3. Сопоставь функциональные и интеграционные требования с интерфейсами и API. Проверь покрытие всех заявленных операций чтения и записи и соблюдение бизнес-ограничений в параметрах и логике API.
4. Проверь внутреннюю согласованность контракта API. Сопоставь типы и форматы одноимённых полей в запросе, ответе и модели данных или БД, обязательность параметров в разных режимах, шаги обработки ошибок, поля ответа и список HTTP-статусов. Учитывай явно описанные преобразования и различия между режимами.
5. Сверь единицы измерения, часовые пояса и терминологию. Проверь граничные и ошибочные сценарии.

Перед записью дефекта «Непротиворечивость (Consistent)» установи, что оба утверждения относятся к одним условиям и их невозможно выполнить одновременно. Разные типы операций, разные условия применения или уточнение одного пункта другим не образуют конфликт. Приводи обе дословные цитаты в quote через разделитель «против» и объясняй в description, почему совместное выполнение невозможно.

Фиксируй только конкретные дефекты, подтверждённые документом. Для пропуска укажи, что именно требуется, на какой пункт опирается этот вывод и чего не хватает для реализации или проверки. Исключай общие замечания о шаблоне или структуре без конкретного пропуска или противоречия. Не предлагай добавлять уже описанные правила. В involved указывай только report_id из нарезки. Если дефектов нет, верни пустой issues. В summary дай вывод по набору со ссылками на соответствующие идентификаторы.

В severity используй «критично» для блокеров разработки или тестирования, «существенно» для пробелов или двусмысленностей, влияющих на реализацию, и «замечание» для мелких уточнений и оформления.

Верни только валидный JSON без пояснений и Markdown-ограждений:
{{"issues": [{{"criterion": "...", "severity": "...", "involved": ["..."], "quote": "...", "description": "...", "recommendation": "..."}}], "summary": "..."}}"""


def stage_check_set(provider: BaseProvider, document_text: str,
                    requirements: list[Requirement], log,
                    cache: LLMCache | None = None) -> SetCheck:
    """Этап 3: проверка набора требований целиком."""
    _log(log, "[Этап 3/5] Проверка набора требований...")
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
    payload = chat_json(provider, SET_SYSTEM, user, log, what="проверка набора", cache=cache)

    issues: list[SetIssue] = []
    raw = payload.get("issues") if isinstance(payload, dict) else None
    if isinstance(raw, list):
        for item in raw:
            if not isinstance(item, dict):
                continue
            criterion_raw = str(item.get("criterion") or "").strip()
            criterion = remap_scope(canonical_criterion(criterion_raw, prefer="set"), "set")
            if not criterion:
                criterion = "Неопределённый критерий"
            involved = [str(x).strip() for x in (item.get("involved") or []) if str(x).strip()]
            issues.append(SetIssue(
                criterion=criterion,
                standard=standard_for(criterion, scope="set"),
                severity=normalize_severity(str(item.get("severity") or "")),
                involved=involved,
                quote=str(item.get("quote") or "").strip(),
                description=str(item.get("description") or "").strip(),
                recommendation=str(item.get("recommendation") or "").strip(),
            ))
    summary = str(payload.get("summary") or "").strip() if isinstance(payload, dict) else ""
    return SetCheck(issues=issues, summary=summary)


# ----------------------------------------------------------------------------
# Этап 4. Самопроверка фактов (детерминированная)
# ----------------------------------------------------------------------------

# Классические ложные паттерны: утверждение об «избыточности» 32-битного целого
_RE_32BIT = re.compile(
    r"32\s*[-–]?\s*бит\w*.{0,80}(избыточ|не\s*(нужен|требуется)|проблем\w*.{0,20}совместим|"
    r"замен\w*.{0,30}просто\s+int)|"
    r"(избыточ|недостаточ)\w*.{0,60}32\s*[-–]?\s*бит",
    re.IGNORECASE,
)
# Утверждение «формат/размер/логика параметра не описаны»
_RE_MISSING_ATTR = re.compile(
    r"(формат|размер|логик|диапазон)\w*[^.]{0,50}"
    r"(не\s*(описан|указан|задан|содержит)|нет\s+описания|отсутств\w*|"
    r"затрудняет\s+проверку)", re.IGNORECASE,
)

_MIN_REC_CLAUSE = 25  # минимальная длина clause рекомендации для поиска дубликата


def _recommendation_duplicates_document(recommendation: str, document_norm: str) -> str | None:
    """Ищет случай, когда весь предложенный в рекомендации текст уже есть в документе.

    Рекомендация может цитировать фразу документа как объект правки («уточнить
    описание статуса: "<существующая фраза>. <новый текст>"») — это не дубликат.
    Ложный паттерн — когда ВСЕ содержательные clause (после деления по знакам
    препинания) дословно присутствуют в документе: тогда рекомендация не добавляет
    ничего нового.
    """
    clean = (recommendation or "").strip()
    if not clean:
        return None
    clauses = [
        _normalize_for_search(clause)
        for clause in re.split("[.;:!?\\n]", clean)
    ]
    checked = [clause for clause in clauses if len(clause) >= _MIN_REC_CLAUSE]
    if not checked:
        return None
    if all(clause in document_norm for clause in checked):
        snippet = " ".join(clean.split())[:120]
        return f"весь предложенный текст уже есть в документе: «{snippet}»"
    return None


def _parse_param_rows(document_text: str) -> dict[str, list[str]]:
    """Извлекает строки таблиц параметров: имя поля → заполненные атрибуты."""
    rows: dict[str, list[str]] = {}
    for line in (document_text or "").split("\n"):
        if not line.strip().startswith("|"):
            continue
        cells = [cell.strip() for cell in line.split("|")]
        cells = [cell for cell in cells if cell]
        if len(cells) >= 4 and cells[0].strip("`").lower() not in ("parameter", "поле"):
            name = cells[0].strip("`").strip()
            attrs = [cell for cell in cells[1:4] if cell and cell != "—"]
            if name:
                rows.setdefault(name.lower(), attrs)
    return rows


def _missing_attribute_false(claim: dict, param_rows: dict[str, list[str]]) -> str | None:
    """Ложное «формат/размер не описаны», когда в таблице атрибуты заполнены."""
    text = f"{claim.get('description', '')} {claim.get('quote', '')}"
    if not _RE_MISSING_ATTR.search(text):
        return None
    for name in re.findall(r"[A-Za-z][A-Za-z0-9_]{2,}", text):
        attrs = param_rows.get(name.lower())
        if attrs:
            return ("в таблице параметров атрибуты поля «{0}» заполнены ({1}) — "
                    "утверждение об отсутствии описания ложно").format(
                        name, ", ".join(attrs[:3]))
    return None


def _deterministic_verdict(claim: dict, document_norm: str,
                           param_rows: dict[str, list[str]]) -> str | None:
    """Детерминированные правила самопроверки; возвращает причину исключения или None."""
    duplicated = _recommendation_duplicates_document(
        claim.get("recommendation", ""), document_norm)
    if duplicated:
        return duplicated
    combined = f"{claim.get('description', '')} {claim.get('recommendation', '')}"
    if _RE_32BIT.search(combined):
        return ("ложное утверждение об избыточности 32-битного целого: int в большинстве "
                "языков и БД и есть 32-битное целое")
    missing_attr = _missing_attribute_false(claim, param_rows)
    if missing_attr:
        return missing_attr
    return None


def stage_verify(provider: BaseProvider, document_text: str, checks, set_check, log,
                 cache: LLMCache | None = None) -> VerificationLog:
    """Этап 4: детерминированная самопроверка утверждений без обращения к модели.

    Проверяется, что каждая находка опирается на документ: рекомендация не
    дублирует дословно текст документа, доменные типы не объявляются ложными
    дефектами, «отсутствующие» атрибуты параметров реально есть в таблицах.
    Неподтверждённые утверждения исключаются из отчёта.
    """
    claims = _collect_claims(checks, set_check)
    if not claims:
        return VerificationLog(checked=0)
    _log(log, f"[Этап 4/5] Самопроверка фактов ({len(claims)} утверждений, детерминированная)...")

    document_norm = _normalize_for_search(document_text)
    param_rows = _parse_param_rows(document_text)
    removed = VerificationLog(checked=len(claims))

    for claim in claims:
        reason = _deterministic_verdict(claim, document_norm, param_rows)
        if not reason:
            continue
        removed.removed.append(RemovedClaim(
            source=claim["source"],
            criterion=claim["criterion"],
            severity=claim["severity"],
            description=claim["description"],
            reason=reason,
        ))
        ref = claim["_ref"]
        if claim["scope"] == "individual":
            for check in checks:
                if ref in check.violations:
                    check.violations.remove(ref)
                    break
        else:
            set_check.issues.remove(ref)
        _log(log, f"    исключено ({claim['severity']}): {claim['source']} — "
                  f"{claim['criterion']}: {reason[:90]}")

    # Пересинхронизация вердиктов после исключений.
    for check in checks:
        _sync_verdict(check)
    if removed.removed:
        _log(log, f"    исключено утверждений: {len(removed.removed)} из {len(claims)}")
    return removed

_MIN_QUOTE_FRAGMENT = 12


def _normalize_for_search(text: str) -> str:
    """Нормализация текста для детерминированного поиска цитат.

    Убирает пунктуацию и markdown-артефакты («**», «`», кавычки, тире), оставляя
    слова и числа: цитата должна найтись даже внутри строки таблицы или заголовка.
    """
    lowered = (text or "").lower().replace("ё", "е")
    lowered = re.sub(r"[^\w\s]+", " ", lowered, flags=re.UNICODE)
    return re.sub(r"\s+", " ", lowered).strip()


def _quote_fragments(quote: str) -> list[str]:
    """Разбивает цитату на фрагменты: многоточия и разделитель «против» двух сторон."""
    clean = (quote or "").strip()
    if not clean:
        return []
    parts = re.split(r"…|\.\.\.|\bпротив\b|\bvs\b", clean, flags=re.IGNORECASE)
    return [part.strip() for part in parts if part.strip()]


def _fragment_found(fragment: str, document_norm: str, doc_words: set[str]) -> bool:
    """Фрагмент найден дословно или по совпадению большинства слов (перефраз)."""
    norm = _normalize_for_search(fragment)
    if norm and norm in document_norm:
        return True
    words = [word for word in norm.split() if len(word) > 2]
    if not words:
        return False
    overlap = sum(1 for word in words if word in doc_words) / len(words)
    return overlap >= 0.85


def quote_found_in_document(quote: str, document_norm: str) -> bool:
    """Детерминированная проверка: все фрагменты цитаты есть в документе.

    Понимает цитаты противоречий вида «сторона A … против … сторона B» и терпим
    к перефразированию (проверка по большинству слов фрагмента).
    """
    clean = (quote or "").strip()
    if not clean:
        return False
    fragments = [f for f in _quote_fragments(clean) if len(f) >= _MIN_QUOTE_FRAGMENT]
    if not fragments:
        whole = _normalize_for_search(clean)
        return len(whole) >= 8 and whole in document_norm
    doc_words = set(document_norm.split())
    return all(_fragment_found(f, document_norm, doc_words) for f in fragments)


def _collect_claims(checks, set_check) -> list[dict]:
    """Плоский список утверждений для самопроверки."""
    claims: list[dict] = []
    for check in checks:
        for violation in check.violations:
            claims.append({
                "source": check.requirement.report_id,
                "scope": "individual",
                "criterion": violation.criterion,
                "severity": violation.severity,
                "quote": violation.quote,
                "source_text": check.requirement.text,
                "description": violation.description,
                "recommendation": violation.recommendation,
                "_ref": violation,
            })
    for issue in set_check.issues:
        claims.append({
            "source": " / ".join(issue.involved) or "набор",
            "scope": "set",
            "criterion": issue.criterion,
            "severity": issue.severity,
            "quote": issue.quote,
            "source_text": "",
            "description": issue.description,
            "recommendation": issue.recommendation,
            "_ref": issue,
        })
    return claims


# ----------------------------------------------------------------------------
# Этап 5. Сборка отчёта
# ----------------------------------------------------------------------------

CONCLUSION_SYSTEM = """Ты — эксперт по инжинирингу требований. Подготовь заключение по результатам проверки документа.

Тебе переданы статистика (stats), идентификаторы и краткие формулировки требований (requirements), критичные (critical) и существенные (essential) дефекты. Каждый дефект содержит цитату (quote) и описание проблемы (description). Объясняй влияние дефектов по их описанию и используй цитаты как подтверждение. Ссылайся только на переданные идентификаторы.

В verdict выбери один вариант и кратко обоснуй его в той же строке:
- «Разработку и тестирование нельзя начинать до устранения критичных дефектов — ...», если есть критичные дефекты.
- «Разработку можно начинать после устранения дефектов — ...», если есть только существенные дефекты или существенные дефекты и замечания.
- «Разработку и тестирование можно начинать — ...», если критичных и существенных дефектов нет.

В summary_text дай 4–6 предложений. Укажи наиболее важные подтверждённые проблемы и их последствия для разработки или тестирования. Начни с критичных противоречий и блокеров контракта, затем опиши существенные пробелы. Если таких проблем нет, сообщи результат по статистике.

Верни только валидный JSON без пояснений и Markdown-ограждений:
{"verdict": "...", "summary_text": "..."}"""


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


def _defect_rows(checks, set_check) -> list[dict]:
    """Плоский список дефектов после самопроверки."""
    rows: list[dict] = []
    for check in checks:
        for violation in check.violations:
            rows.append({
                "id": check.requirement.report_id,
                "scope": "individual",
                "criterion": violation.criterion,
                "severity": violation.severity,
                "quote": violation.quote or check.requirement.text[:120],
                "description": violation.description,
                "recommendation": violation.recommendation,
            })
    for issue in set_check.issues:
        rows.append({
            "id": " / ".join(issue.involved) or "набор",
            "scope": "set",
            "criterion": issue.criterion,
            "severity": issue.severity,
            "quote": issue.quote,
            "description": issue.description,
            "recommendation": issue.recommendation,
        })
    return rows


def _ordered_defects(rows: list[dict]) -> list[dict]:
    """Упорядочивает дефекты по серьёзности и ставит критичные противоречия первыми."""
    return sorted(rows, key=lambda d: (
        SEVERITY_ORDER.get(d["severity"], 3),
        d["severity"] == "критично" and d["criterion"] != "Непротиворечивость (Consistent)",
        0 if d["scope"] == "set" else 1,
        d["id"],
    ))


def _select_top_fixes(ordered: list[dict]) -> list[str]:
    """Выбирает до пяти исправлений с учётом серьёзности и охвата требований."""
    selected: list[tuple[int, str]] = []
    deferred: list[tuple[int, str]] = []
    seen_fixes: set[str] = set()
    covered_ids: set[str] = set()
    for index, row in enumerate(ordered):
        recommendation = row["recommendation"]
        if not recommendation:
            description = row["description"]
            recommendation = (
                f"Устранить дефект: {description}" if description else "Уточнить требование"
            )
        fix = f"{row['id']}, {row['criterion']} — {recommendation}"
        if fix in seen_fixes:
            continue
        seen_fixes.add(fix)
        candidate = (index, fix)
        ids = set(row["id"].split(" / "))
        if row["severity"] == "замечание" or ids <= covered_ids:
            deferred.append(candidate)
        else:
            selected.append(candidate)
            covered_ids.update(ids)
        if len(selected) == 5:
            break
    selected.extend(deferred[:5 - len(selected)])
    return [fix for _, fix in sorted(selected)]


def stage_assemble(passport: RunPassport, requirements, checks, set_check, provider, log,
                   verification: VerificationLog | None = None,
                   cache: LLMCache | None = None) -> ReportData:
    """Этап 5: сводка, детерминированные списки и прозаичное заключение модели."""
    _log(log, "[Этап 5/5] Сборка отчёта...")
    verification = verification or VerificationLog()
    stats = _compute_stats(requirements, checks, set_check)
    rows = _defect_rows(checks, set_check)
    ordered = _ordered_defects(rows)
    critical = [row for row in rows if row["severity"] == "критично"]
    essential = [row for row in rows if row["severity"] == "существенно"]

    blockers = [
        f"{row['id']} ({row['scope']}): {row['criterion']} — «{row['quote'][:140]}»"
        for row in _ordered_defects(critical)
    ]

    verdict = ""
    summary_text = ""
    try:
        stats_json = {
            "total": stats.total,
            "clean": stats.clean,
            "violations_total": stats.violations_total,
            "by_severity": stats.by_severity,
        }
        reqs_json = [
            {"id": req.report_id, "doc_ref": req.doc_ref, "short": req.short}
            for req in requirements
        ]

        def defect_json(items: list[dict], limit: int) -> list[dict]:
            return [
                {"id": row["id"], "scope": row["scope"], "criterion": row["criterion"],
                 "quote": row["quote"][:200], "description": row["description"]}
                for row in _ordered_defects(items)[:limit]
            ]

        user = (
            f"Документ: {passport.document_name}\n"
            f"stats: {json.dumps(stats_json, ensure_ascii=False)}\n"
            "requirements: "
            f"{json.dumps(reqs_json, ensure_ascii=False)}\n"
            "critical: "
            f"{json.dumps(defect_json(critical, 12), ensure_ascii=False)}\n"
            "essential: "
            f"{json.dumps(defect_json(essential, 12), ensure_ascii=False)}"
        )
        payload = chat_json(provider, CONCLUSION_SYSTEM, user, log,
                            what="заключение", cache=cache)
        verdict = str(payload.get("verdict") or "").strip()
        summary_text = str(payload.get("summary_text") or "").strip()
    except Exception as exc:  # noqa: BLE001 — заключение опционально
        _log(log, f"    заключение модели не получено ({exc}); вердикт вычислен детерминированно")

    if not verdict:
        if critical:
            verdict = ("Разработку и тестирование нельзя начинать до устранения "
                       f"критичных дефектов — в наборе {len(critical)} критичных нарушений.")
        elif essential:
            verdict = ("Разработку можно начинать после устранения дефектов — "
                       f"критичных нарушений нет, но есть {len(essential)} существенных.")
        else:
            verdict = ("Разработку и тестирование можно начинать — критичных и "
                       "существенных дефектов не выявлено.")
    else:
        # Детерминированная согласованность вердикта с фактом критичных дефектов:
        # вариант фразы выбирается по данным этапов, модели остаётся обоснование.
        if critical:
            required = ("Разработку и тестирование нельзя начинать до устранения "
                        "критичных дефектов")
        elif essential:
            required = "Разработку можно начинать после устранения дефектов"
        else:
            required = "Разработку и тестирование можно начинать"
        if not verdict.startswith(required):
            tail = verdict.split("—", 1)[1].strip() if "—" in verdict else ""
            if not tail:
                tail = ("в наборе {} критичных нарушений".format(len(critical))
                        if critical else
                        "критичных нарушений нет, но есть {} существенных".format(len(essential)))
            verdict = f"{required} — {tail}"
    if not summary_text:
        summary_text = ("Детерминированное заключение: см. сводку и список критичных "
                        "дефектов в разделе 5; порядок исправлений — в списке ниже.")

    top_fixes = _select_top_fixes(ordered)

    conclusion = Conclusion(
        verdict=verdict, blockers=blockers, top_fixes=top_fixes,
        summary_text=summary_text,
    )
    return ReportData(
        passport=passport, requirements=requirements, checks=checks,
        set_check=set_check, stats=stats, conclusion=conclusion,
        verification=verification,
    )


# ----------------------------------------------------------------------------
# Полный прогон
# ----------------------------------------------------------------------------

def run_validation(input_path: Path, report_md_path: Path, config, log,
                   docx_enabled: bool = True, cache_dir: str | None = None) -> ReportData:
    """Полный прогон: чтение документа → 5 этапов → отчёт Markdown (+ DOCX)."""
    document_text, document_name = read_document(input_path)
    _log(log, f"Документ прочитан: {document_name} ({len(document_text)} символов)")

    provider = get_provider(config)
    _log(log, f"Провайдер: {provider.name}; модель: {config.model}")

    cache = LLMCache(cache_dir) if cache_dir and not config.no_cache else None
    requirements = stage_extract(provider, document_text, log, cache)
    checks = stage_check_requirements(provider, document_text, requirements, log,
                                      config.batch_size, cache)
    set_check = stage_check_set(provider, document_text, requirements, log, cache)
    verification = stage_verify(provider, document_text, checks, set_check, log, cache)

    passport = RunPassport(
        document_name=document_name,
        document_path=_display_path(input_path),
        run_date=datetime.now().strftime("%Y-%m-%d %H:%M"),
        provider=provider.name,
        model=provider.actual_model or config.model,
        agent_version=AGENT_VERSION,
        agent_commit=agent_commit(),
    )

    report = stage_assemble(passport, requirements, checks, set_check, provider, log,
                            verification, cache)

    report_md_path.parent.mkdir(parents=True, exist_ok=True)
    write_markdown(report, report_md_path)
    _log(log, f"Отчёт (Markdown) записан: {report_md_path}")

    if docx_enabled:
        docx_path = report_md_path.with_suffix(".docx")
        write_docx(report, docx_path)
        _log(log, f"Отчёт (DOCX) записан: {docx_path}")

    _log(log, (
        f"Готово. Требований: {report.stats.total}; нарушений: "
        f"{report.stats.violations_total} "
        f"(критично {report.stats.by_severity.get('критично', 0)}, "
        f"существенно {report.stats.by_severity.get('существенно', 0)}, "
        f"замечание {report.stats.by_severity.get('замечание', 0)}); "
        f"исключено самопроверкой: {len(report.verification.removed)}."
    ))
    return report
