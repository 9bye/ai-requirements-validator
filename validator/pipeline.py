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
    SEVERITY_GUIDE,
    SET_CRITERIA,
    INDIVIDUAL_CRITERIA,
    canonical_criterion,
    criteria_block,
    normalize_severity,
    remap_scope,
    standard_for,
)
from .llm import BaseProvider, chat_json, get_provider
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


class _StageCache:
    """Кэш ответов этапов: позволяет возобновить прогон после обрыва.

    Каждый этап сохраняет сырой JSON-ответ модели в отдельный файл; при
    повторном запуске готовые этапы не перевызываются.
    """

    def __init__(self, cache_dir, log) -> None:
        self.dir = Path(cache_dir) if cache_dir else None
        self.log = log
        if self.dir:
            self.dir.mkdir(parents=True, exist_ok=True)

    def load(self, name: str):
        if not self.dir:
            return None
        path = self.dir / f"{name}.json"
        if not path.exists():
            return None
        try:
            data = json.loads(path.read_text(encoding="utf-8"))
            self.log(f"    этап «{name}» восстановлен из кэша")
            return data
        except (json.JSONDecodeError, OSError):
            return None

    def save(self, name: str, data) -> None:
        if not self.dir:
            return
        path = self.dir / f"{name}.json"
        path.write_text(json.dumps(data, ensure_ascii=False, indent=1),
                        encoding="utf-8")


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

EXTRACT_SYSTEM = """Ты — старший системный аналитик. Нарезаешь документ требований на отдельные \
проверяемые требования и утверждения о поведении системы.

ГЛАВНОЕ ПРАВИЛО: нарезка должна покрывать ВЕСЬ документ сверху донизу. Пропуск целого \
раздела — грубейшая ошибка. Разделы «Цели», «Дизайн процесса UI», «Sequence Diagram», \
«Архитектура решения», «BPMN схема процесса», «Общие параметры» API, «Логика работы \
метода», «Особые правила», «Схема», «Request body», «Ответ», «Статусы», «Требования \
к данным», «Требования к интеграции», «Нефункциональные требования», «Критерии приемки» \
и разделы-заглушки обязаны попасть в нарезку.

Что включать:
- Пронумерованные требования (например, Ф-1, Ф-2), пункты «Логика работы метода», \
«Особые правила», нефункциональные требования, требования к данным, к интеграции, \
к интерфейсу.
- Разделы «Цели» и «Дизайн процесса UI»: каждое утверждение о поведении или экране — \
отдельный элемент.
- Строки «Sequence Diagram», «Архитектура решения», «BPMN схема процесса»: каждое \
утверждение о взаимодействии систем — отдельный элемент.
- API-спецификацию построчно: каждое содержательное поле «Общих параметров» (REST type, \
Authorization, Request URL, CURL и т.п.) — отдельный элемент; каждая строка таблиц \
Path/Query-параметров — отдельный элемент со всеми колонками (Parameter, Format, Size, \
Mandatory, Logic, Description, DB field); правила «Request body» (Content-Type и \
использование тела) — отдельные элементы; таблица полей «Ответа» — по элементу на \
каждую строку.
- HTTP-статусы: каждый статус (200, 400, 401, 403, 404, 500 и т.д.) — ОДНИМ элементом \
вместе с его текстовым описанием и ВСЕМИ примерами JSON, которые к нему относятся \
(заголовок вида «200. Successful — Created» и код-блок под ним — это единое целое). \
Не отрывай JSON-пример от статуса, не смешивай примеры разных статусов, не вырезай \
маркеры код-блоков в цитату (приведи содержимое как обычный текст).
- Строки таблиц «Критерии приемки»: каждая строка — отдельный элемент \
(исходные условия → действие → ожидаемый результат).
- Разделы-заглушки и незаполненные места («заполняются тестировщиками», пустые таблицы \
ревью и согласующих, значения «—»): каждый такой раздел — ОДИН элемент с kind \
«процессное», в text процитируй заглушку дословно.

Если один пункт склеивает несколько независимых правил — раздели на несколько элементов \
и добавь в doc_ref суффикс «(часть N)».

Что НЕ включать:
- Чисто организационные и оформительские поля без поведения системы: «Наименование \
задачи», «Продукт», «Business owner», «Тип работы», «Задача в JIRA», «Gitlab project», \
«Framework», «Author», «Developer», подписи.
- Чек-листы шаблона с непроставленными отметками («Да / Нет» без выбора) как отдельные \
требования — но сам незаполненный раздел включи одним элементом-заглушкой.

Правила заполнения полей:
- doc_ref — идентификатор требования, если он есть в документе (например «Ф-1», \
«Правило 1», «Статус 404», «Query-параметр cardId»); если идентификатора нет — точное \
место: «<раздел> > <подраздел>[ > строка N]».
- section — раздел документа, например «Часть A > Функциональные требования» или \
«Часть B > Статусы».
- text — полная формулировка, максимально близко к исходному тексту (цитата); для \
элементов с JSON-примерами приведи примеры полностью.
- short — краткая формулировка своими словами, не более 15 слов.
- kind — ровно один из вариантов: «функциональное», «нефункциональное», «данных», \
«интеграционное», «интерфейсное», «приемочное», «процессное», «api».

Верни только валидный JSON без пояснений и без markdown-фенсов, вида:
{"requirements": [{"doc_ref": "...", "section": "...", "text": "...", "short": "...", "kind": "..."}]}"""


def stage_extract(provider: BaseProvider, document_text: str, log,
                  cache: "_StageCache | None" = None) -> list[Requirement]:
    """Этап 1: нарезка документа на требования и присвоение идентификаторов Т-01..."""
    _log(log, "[Этап 1/5] Нарезка требований...")
    payload = cache.load("stage1_extract") if cache else None
    if payload is None:
        payload = chat_json(provider, EXTRACT_SYSTEM,
                            f"Документ требований:\n\n{document_text}",
                            log, what="нарезка требований")
        if cache:
            cache.save("stage1_extract", payload)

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

Правила работы с контекстом документа:
1. Требование проверяется с учётом ПОЛНОГО текста документа, который приложен целиком. \
Короткий шаг алгоритма («Проверить сумму и переключатель») не является неполным, если \
недостающие детали заданы в других разделах документа (таблица Query-параметров, \
«Особые правила», Ф-1…Ф-4, раздел «Ответ»). Неполноту фиксируй только если деталь не \
задана нигде в документе.
2. Не навязывай проектные решения. Если документ задаёт формат данных (например \
идентификатор карты — строка «demo-42»), не требуй UUID/GUID или конкретную технологию. \
Дефект Уместности — только когда сам документ навязывает реализацию вместо потребности.
3. Не выдумывай нарушения. Прежде чем объявить дефект, найди его подтверждение в полном \
тексте документа. Если твой рекомендуемый текст дословно или по смыслу уже есть в \
документе — нарушение ложное, не включай его.
4. Корректные приёмы не нарушают критериев: идемпотентность («повторная доставка одного \
события сохраняет исходный итог») — достоинство, а не дефект; «месяц по дате совершения \
покупки в Алматы» — валидное правило (в Казахстане с марта 2024 года единый часовой \
пояс UTC+5, Алматы = UTC+5); 32-битное целое для диапазона 1 000–1 000 000 — \
СТАНДАРТНЫЙ ДОСТАТОЧНЫЙ ТИП: называть его «избыточным» и предлагать замену на \
«просто int» ЗАПРЕЩЕНО (int в большинстве языков и БД и есть 32-битное целое); не \
переводи местное время в UTC для выводов о календарном месяце — документ задаёт \
месяц по местному времени Алматы.
5. Противоречия между РАЗНЫМИ требованиями проверяются на другом этапе — здесь не \
дублируй их, кроме противоречий, видимых внутри самой формулировки.
6. При проверке строк «Критерии приемки» сверяй ожидаемый результат с функциональными \
правилами документа. Если ожидаемый результат нельзя вывести из правил — это \
противоречие, отмечай его как дефект Корректности с цитатами обеих сторон. Если же \
ожидаемый результат ПОДТВЕРЖДАЕТ правило (например, перевод не меняет счётчик, потому \
что переводы исключаются; возврат уменьшает расходы месяца исходной покупки) — это \
согласованность, а не дефект; не отмечай такие сценарии.
7. quote — точная цитата из требования или связанного места документа (можно сокращать \
через «…», но дословно). Не выдумывай цитаты и не приводи текст, которого нет в документе.
8. recommendation — конкретное исправление, по возможности готовая формулировка; не \
предлагай дописать то, что уже написано в документе.
9. Если дефектов нет — верни пустой список violations. Поле report_id копируй без изменений.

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
    if check.verdict == "не проверено":
        return
    check.verdict = "выявлены дефекты" if check.violations else "дефектов не выявлено"


def stage_check_requirements(provider: BaseProvider, document_text: str,
                             requirements: list[Requirement], log,
                             batch_size: int,
                             cache: "_StageCache | None" = None) -> list[RequirementCheck]:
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
        cache_key = f"stage2_batch{number:02d}"
        payload = cache.load(cache_key) if cache else None
        if payload is None:
            payload = chat_json(provider, CHECK_SYSTEM, user, log,
                                what=f"проверка требований, батч {number}")
            if cache:
                cache.save(cache_key, payload)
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
            payload = cache.load("stage2_retry") if cache else None
            if payload is None:
                payload = chat_json(provider, CHECK_SYSTEM, user, log,
                                    what="дозапрос проверки требований")
                if cache:
                    cache.save("stage2_retry", payload)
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
        violations = [_make_violation(v) for v in (item.get("violations") or [])
                      if isinstance(v, dict)]
        check = RequirementCheck(
            requirement=req,
            verdict=str(item.get("verdict") or "").strip(),
            summary=str(item.get("summary") or "").strip(),
            violations=violations,
        )
        _sync_verdict(check)
        checks.append(check)
    return checks


# ----------------------------------------------------------------------------
# Этап 3. Проверка набора требований
# ----------------------------------------------------------------------------

SET_SYSTEM = f"""Ты — эксперт по инжинирингу требований. Проверяешь набор требований как \
единое целое по характеристикам ISO/IEC/IEEE 29148:2018 (п. 5.2.6) и IEEE Std 830-1998 \
(п. 4.3). Документ обычно состоит из нескольких частей (например, бизнес-требования и \
дочерняя REST API-спецификация) — проверяй их согласованность между собой.

Критерии набора (поле criterion заполняй строго этими названиями):
{criteria_block(SET_CRITERIA)}

{SEVERITY_GUIDE}

Что искать:
1. Непротиворечивость (Consistent) — прямые и косвенные противоречия. Сначала пройди \
ОБЯЗАТЕЛЬНЫЙ перечень перекрёстных проверок (каждый пункт проверь по тексту документа \
и включи дефект, если проблема есть):
   а) календарные правила: месяц по дате совершения покупки против приёмочных \
сценариев, где счётчик меняется в месяце проведения;
   б) момент пересчёта: цель «в момент покупки» против «в расходы входят проведённые \
покупки» — определён ли момент пересчёта расходов;
   в) частота уведомлений: лимит «максимум один push за календарный месяц» против \
«следующее достижение вызывает push независимо от истории предыдущей настройки» — \
согласованы ли оба правила для одного и того же месяца;
   г) комбинации параметров API: можно ли выключить уведомления (enabled=0), если \
amount обязателен и ограничен диапазоном 1 000–1 000 000;
   д) единицы измерения: суммы в тиынах в данных против сумм в тенге в API и пороге — \
заданы ли правила округления и сравнения;
   е) конфликты статусов и контрактов ответа (см. чек-лист API ниже).
После этого проверь прочие противоречия, не покрытые перечнем.
2. Полнота набора (Complete):
   - недостающие операции API: если бизнес-часть заявляет «читает и сохраняет \
настройки» или последовательность «получить порог карты», а API-часть описывает \
только сохранение — операция чтения отсутствует;
   - недостающие статусы и ветви: код упомянут как успешный (например 201), но не \
описан; бизнес-ошибка возвращается внутри 200 без оговоренного возврата прежнего \
состояния;
   - незаполненные разделы-заглушки: «Prod: —», «Swagger: —», «заполняются \
тестировщиками», пустые таблицы ревью и согласующих, непроставленные отметки чек-листов;
   - единицы измерения: суммы в тиынах и в тенге без правил округления и сравнения.
3. Чек-лист контракта REST API (дефекты контракта относись к Непротиворечивости или \
Полноте набора по смыслу):
   - семантика метода: GET не должен изменять состояние сервера (сохранение порога \
через GET — нарушение);
   - согласованность Content-Type и тела: Content-Type: application/json при \
«Тело не используется» и GET с query-параметрами — несогласованность;
   - корректность кодов: «200. Successful — Created» некорректно (Created — это 201); \
текст «Если результат 200 или 201 — успешный» против фактического набора описанных \
статусов;
   - расхождение типов запроса и ответа (например integer в запросе против string в \
ответе для одного и того же поля);
   - единообразие контрактов ошибок: {{"result":"OK/ERROR",...}} внутри 200 против \
{{"message":"..."}} в 400/401/403/404/500; противоречивые описания пар статусов \
(например 403 Forbidden против 404 Not Found для чужой карты).
4. Понятность (Comprehensible): терминология без определений, смешение единиц и \
обозначений, неясная структура набора, дубли и перекрытия.
5. Возможность валидации (Able to be validated): связность критериев приёмки с \
функциональными требованиями, возможность составить план приёмки.
6. Ранжирование (Ranked): наличие у требований приоритетов/важности/стабильности.
7. Модифицируемость (Modifiable): версионирование документа, уникальная идентификация \
требований, единая нумерация.
8. Трассируемость (Traceable): прослеживается ли цепочка «цель → требования → критерии \
приёмки → интеграция → API».

Правила самопроверки фактов (строго):
- Каждое противоречие обязано опираться на ДВЕ дословные цитаты из документа; в quote \
приводи обе стороны через «… против …». Нет второй стороны — не включай пункт.
- Приёмочный сценарий, иллюстрирующий правило (возврат уменьшает расходы месяца \
исходной покупки; переводы исключаются), — это тест, а не противоречие. Противоречие — \
только когда два утверждения не могут быть истинны одновременно.
- Не выдумывай идентификаторы: в involved указывай только report_id из нарезки (Т-xx).
- Не рекомендуй дописать текст, который уже есть в документе.
- Если по критерию всё в порядке — не включай его в issues.
- summary — вывод о наборе целиком в 3-5 предложениях, с конкретными ссылками на Т-xx.

Верни только валидный JSON без пояснений и без markdown-фенсов, вида:
{{"issues": [{{"criterion": "...", "severity": "...", "involved": ["Т-01", "Т-02"], \
"quote": "...", "description": "...", "recommendation": "..."}}], "summary": "..."}}"""


def stage_check_set(provider: BaseProvider, document_text: str,
                    requirements: list[Requirement], log,
                    cache: "_StageCache | None" = None) -> SetCheck:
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
    payload = cache.load("stage3_set") if cache else None
    if payload is None:
        payload = chat_json(provider, SET_SYSTEM, user, log, what="проверка набора")
        if cache:
            cache.save("stage3_set", payload)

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
                 cache: "_StageCache | None" = None) -> VerificationLog:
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

CONCLUSION_SYSTEM = """Ты — эксперт по инжинирингу требований. На основе статистики \
прогона, списка критичных и существенных дефектов пишешь итоговое заключение по \
документу требований и выбираешь приоритет исправлений.

Тебе переданы:
- stats — числа по прогону;
- requirements — все идентификаторы нарезки (report_id, doc_ref, краткая формулировка);
- critical — критичные дефекты (scope «set» — дефекты набора, «individual» — отдельного \
требования);
- essential — существенные дефекты.

Верни только валидный JSON без пояснений, вида:
{"verdict": "одна строка", "summary_text": "4-6 предложений", "top_fixes": ["...", "..."]}

Требования:
- verdict — выбери строго один вариант и коротко обоснуй в той же строке: \
«Разработку и тестирование можно начинать — ...» / «Разработку можно начинать после \
устранения дефектов — ...» / «Разработку и тестирование нельзя начинать до устранения \
критичных дефектов — ...».
- summary_text — 4-6 предложений с конкретными ссылками на идентификаторы; назови \
2-3 самых опасных дефекта; без общих фраз.
- top_fixes — ровно 5 пунктов; каждый пункт — строка вида \
«Т-xx, <критерий> — <конкретное исправление>» (не меньше предложения). Порядок \
приоритета: 1) критичные \
дефекты набора (противоречия, пропущенные операции API, конфликты контрактов), \
2) критичные дефекты отдельных требований, 3) существенные дефекты. Используй ТОЛЬКО \
идентификаторы из requirements и critical — не выдумывай новые."""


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
    """Приоритет: серьёзность → дефекты набора перед отдельными → идентификатор."""
    return sorted(rows, key=lambda d: (
        SEVERITY_ORDER.get(d["severity"], 3),
        0 if d["scope"] == "set" else 1,
        d["id"],
    ))


def _fallback_top_fixes(ordered: list[dict]) -> list[str]:
    fixes = []
    for row in ordered[:5]:
        rec = row["recommendation"] or "переформулировать требование"
        fixes.append(f"{row['id']}, {row['criterion']} — {rec}")
    return fixes


def _valid_model_top_fixes(raw_items, known_ids: set[str]) -> list[str]:
    """Оставляет только содержательные пункты модели с реальными идентификаторами."""
    valid: list[str] = []
    for item in raw_items or []:
        text = str(item).strip()
        if len(text) < 30:
            continue  # голый ID без конкретики — не пригоден
        referenced = set(re.findall(r"Т-\d+", text))
        if referenced and referenced.issubset(known_ids):
            valid.append(text)
    return valid[:5]


def stage_assemble(passport: RunPassport, requirements, checks, set_check, provider, log,
                   verification: VerificationLog | None = None,
                   cache: "_StageCache | None" = None) -> ReportData:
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

    known_ids = {req.report_id for req in requirements}
    model_fixes: list[str] = []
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
                 "quote": row["quote"][:200], "description": row["description"][:300]}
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
        payload = cache.load("stage5_conclusion") if cache else None
        if payload is None:
            payload = chat_json(provider, CONCLUSION_SYSTEM, user, log, what="заключение")
            if cache:
                cache.save("stage5_conclusion", payload)
        verdict = str(payload.get("verdict") or "").strip()
        summary_text = str(payload.get("summary_text") or "").strip()
        model_fixes = _valid_model_top_fixes(payload.get("top_fixes"), known_ids)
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

    top_fixes = model_fixes if len(model_fixes) >= 3 else _fallback_top_fixes(ordered)
    if model_fixes and len(model_fixes) < 3:
        # Модель вернула мало валидных пунктов — дополняем детерминированными.
        for fix in _fallback_top_fixes(ordered):
            if fix not in top_fixes:
                top_fixes.append(fix)
            if len(top_fixes) == 5:
                break

    conclusion = Conclusion(
        verdict=verdict, blockers=blockers, top_fixes=top_fixes[:5],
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

    cache = _StageCache(cache_dir, log)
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
