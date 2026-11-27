"""Конфигурация агента: провайдер LLM, модель, параметры пайплайна."""
from __future__ import annotations

import os
from dataclasses import dataclass

try:
    from dotenv import load_dotenv
except ImportError:  # pragma: no cover
    def load_dotenv(*_args, **_kwargs) -> bool:
        return False


PROVIDERS = ("gemini", "openai", "zai")

DEFAULT_GEMINI_MODEL = "gemini-2.5-flash"
DEFAULT_OPENAI_MODEL = "gpt-4o-mini"
DEFAULT_TEMPERATURE = 0.1
DEFAULT_BATCH_SIZE = 6


@dataclass
class Config:
    """Настройки прогона."""

    provider: str
    model: str
    temperature: float = DEFAULT_TEMPERATURE
    batch_size: int = DEFAULT_BATCH_SIZE
    gemini_api_key: str = ""
    openai_api_key: str = ""
    openai_base_url: str = "https://api.openai.com/v1"
    no_cache: bool = False


def _env_int(name: str, default: int) -> int:
    try:
        return int(os.getenv(name, "").strip() or default)
    except ValueError:
        return default


def _env_float(name: str, default: float) -> float:
    try:
        return float(os.getenv(name, "").strip() or default)
    except ValueError:
        return default


def load_config(provider: str | None = None, model: str | None = None,
                batch_size: int | None = None, *, no_cache: bool = False) -> Config:
    """Собирает конфигурацию из аргументов CLI и переменных окружения (.env).

    Приоритет: аргумент CLI → переменная окружения → значение по умолчанию.
    """
    load_dotenv()

    resolved_provider = (provider or os.getenv("PROVIDER", "") or "gemini").strip().lower()
    if resolved_provider not in PROVIDERS:
        raise ValueError(
            f"Неизвестный провайдер «{resolved_provider}». Доступны: {', '.join(PROVIDERS)}"
        )

    temperature = _env_float("LLM_TEMPERATURE", DEFAULT_TEMPERATURE)
    resolved_batch = batch_size if batch_size else _env_int("BATCH_SIZE", DEFAULT_BATCH_SIZE)
    if resolved_batch < 1:
        resolved_batch = 1

    if resolved_provider == "gemini":
        resolved_model = (
            model or os.getenv("GEMINI_MODEL", "").strip() or DEFAULT_GEMINI_MODEL
        )
        return Config(
            provider=resolved_provider,
            model=resolved_model,
            temperature=temperature,
            batch_size=resolved_batch,
            no_cache=no_cache,
            gemini_api_key=os.getenv("GEMINI_API_KEY", "").strip(),
        )

    if resolved_provider == "openai":
        resolved_model = model or os.getenv("OPENAI_MODEL", "").strip() or DEFAULT_OPENAI_MODEL
        return Config(
            provider=resolved_provider,
            model=resolved_model,
            temperature=temperature,
            batch_size=resolved_batch,
            no_cache=no_cache,
            openai_api_key=os.getenv("OPENAI_API_KEY", "").strip(),
            openai_base_url=os.getenv("OPENAI_BASE_URL", "").strip()
            or "https://api.openai.com/v1",
        )

    # zai — обёртка над локальным CLI `z-ai chat`; модель фиксируется в паспорте
    # по фактическому значению из ответа.
    resolved_model = model or os.getenv("ZAI_MODEL", "").strip() or "glm-4-plus"
    return Config(
        provider=resolved_provider,
        model=resolved_model,
        temperature=temperature,
        batch_size=resolved_batch,
        no_cache=no_cache,
    )
