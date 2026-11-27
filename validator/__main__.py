"""CLI агента: python -m validator <документ> <отчёт.md>"""
from __future__ import annotations

import argparse
import sys
import time
from pathlib import Path

from .config import PROVIDERS, load_config
from .pipeline import run_validation


def _log(message: str) -> None:
    print(f"[{time.strftime('%H:%M:%S')}] {message}", flush=True)


def main(argv=None) -> int:
    parser = argparse.ArgumentParser(
        prog="validator",
        description=(
            "Агент проверки требований: нарезает документ на требования, проверяет каждое "
            "и набор целиком по ISO/IEC/IEEE 29148:2018 и IEEE Std 830-1998, самопроверяет "
            "факты и пишет отчёт."
        ),
    )
    parser.add_argument("input", help="путь к документу требований (.md / .txt / .pdf)")
    parser.add_argument("report", help="путь к файлу отчёта Markdown (.md); рядом будет создан .docx")
    parser.add_argument("--provider", choices=PROVIDERS, default=None,
                        help="провайдер LLM (по умолчанию из .env: PROVIDER, иначе gemini)")
    parser.add_argument("--model", default=None, help="имя модели (по умолчанию из .env)")
    parser.add_argument("--batch-size", type=int, default=None,
                        help="сколько требований проверять за один вызов LLM (по умолчанию 6)")
    parser.add_argument("--no-docx", action="store_true",
                        help="не создавать DOCX-копию отчёта")
    parser.add_argument("--cache-dir", default=None,
                        help="папка кэша ответов этапов: позволяет возобновить "
                             "прерванный прогон без повторных вызовов LLM")
    parser.add_argument("--no-cache", action="store_true",
                        help="отключить чтение и запись кэша ответов LLM")
    args = parser.parse_args(argv)

    input_path = Path(args.input)
    report_path = Path(args.report)
    if report_path.suffix.lower() != ".md":
        print("Ошибка: путь к отчёту должен заканчиваться на .md "
              "(DOCX-копия будет создана рядом автоматически).", file=sys.stderr)
        return 2

    try:
        config = load_config(args.provider, args.model, args.batch_size, no_cache=args.no_cache)
    except ValueError as exc:
        print(f"Ошибка конфигурации: {exc}", file=sys.stderr)
        return 2

    try:
        report = run_validation(input_path, report_path, config, _log,
                                docx_enabled=not args.no_docx,
                                cache_dir=args.cache_dir)
    except (ValueError, RuntimeError) as exc:
        print(f"Ошибка прогона: {exc}", file=sys.stderr)
        return 1

    print()
    print("Итог:", report.conclusion.verdict)
    return 0


if __name__ == "__main__":
    raise SystemExit(main())
