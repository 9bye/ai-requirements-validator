"""Слой обращения к LLM: мульти-провайдер.

Поддерживаются:
- gemini  — Google Gemini (бесплатный ключ из Google AI Studio);
- openai  — любой OpenAI-совместимый API (OpenAI, vLLM, Ollama и т.п.);
- zai     — обёртка над локальным CLI `z-ai chat` (используется для прогонов
  в среде разработки; модель фиксируется по фактическому ответу).
"""
from __future__ import annotations

import json
import subprocess
import tempfile
import time
from pathlib import Path

import httpx


class LLMError(RuntimeError):
    """Ошибка обращения к LLM или разбора ответа."""


_JSON_DECODER = json.JSONDecoder()


def extract_json(text: str):
    """Извлекает первый валидный JSON-объект или массив из ответа модели.

    Терпимо к markdown-фенсам ```json ...``` и пояснительному тексту вокруг JSON.
    """
    t = text.strip()
    if t.startswith("```"):
        first_newline = t.find("\n")
        t = t[first_newline + 1:] if first_newline != -1 else t.strip("`")
        if t.rstrip().endswith("```"):
            t = t.rstrip()[:-3]
    for index, char in enumerate(t):
        if char in "{[":
            try:
                obj, _ = _JSON_DECODER.raw_decode(t[index:])
                return obj
            except json.JSONDecodeError:
                continue
    raise LLMError("в ответе модели не найден валидный JSON")


class BaseProvider:
    """Базовый провайдер: метод chat(system, user) -> str."""

    name = "base"

    def __init__(self, model: str) -> None:
        self.model = model
        self.actual_model = model  # уточняется по ответу, если провайдер сообщает модель

    def chat(self, system: str, user: str) -> str:
        raise NotImplementedError


class GeminiProvider(BaseProvider):
    """Google Gemini через REST API (Generative Language API)."""

    name = "gemini"
    API_URL = "https://generativelanguage.googleapis.com/v1beta/models/{model}:generateContent"

    def __init__(self, model: str, api_key: str, temperature: float) -> None:
        super().__init__(model)
        if not api_key:
            raise LLMError(
                "GEMINI_API_KEY не задан. Получите бесплатный ключ на "
                "https://aistudio.google.com/ и укажите его в .env (см. README)."
            )
        self.api_key = api_key
        self.temperature = temperature

    def chat(self, system: str, user: str) -> str:
        url = self.API_URL.format(model=self.model)
        payload = {
            "system_instruction": {"parts": [{"text": system}]},
            "contents": [{"role": "user", "parts": [{"text": user}]}],
            "generationConfig": {
                "temperature": self.temperature,
                "maxOutputTokens": 8192,
                "responseMimeType": "application/json",
            },
        }
        try:
            response = httpx.post(
                url, params={"key": self.api_key}, json=payload, timeout=180
            )
        except httpx.HTTPError as exc:
            raise LLMError(f"Сетевая ошибка при обращении к Gemini: {exc}") from exc
        if response.status_code != 200:
            raise LLMError(
                f"Gemini вернул HTTP {response.status_code}: {response.text[:300]}"
            )
        data = response.json()
        try:
            return data["candidates"][0]["content"]["parts"][0]["text"]
        except (KeyError, IndexError, TypeError) as exc:
            raise LLMError(f"Неожиданный формат ответа Gemini: {str(data)[:300]}") from exc


class OpenAICompatibleProvider(BaseProvider):
    """Любой OpenAI-совместимый API: OpenAI, vLLM, Ollama и т.п."""

    name = "openai"

    def __init__(self, model: str, api_key: str, base_url: str, temperature: float) -> None:
        super().__init__(model)
        if not api_key:
            raise LLMError(
                "OPENAI_API_KEY не задан. Укажите ключ и, при необходимости, "
                "OPENAI_BASE_URL в .env (см. README)."
            )
        self.api_key = api_key
        self.base_url = base_url.rstrip("/")
        self.temperature = temperature

    def chat(self, system: str, user: str) -> str:
        url = f"{self.base_url}/chat/completions"
        headers = {"Authorization": f"Bearer {self.api_key}"}
        payload = {
            "model": self.model,
            "messages": [
                {"role": "system", "content": system},
                {"role": "user", "content": user},
            ],
            "temperature": self.temperature,
        }
        try:
            response = httpx.post(url, headers=headers, json=payload, timeout=180)
        except httpx.HTTPError as exc:
            raise LLMError(f"Сетевая ошибка при обращении к {self.base_url}: {exc}") from exc
        if response.status_code != 200:
            raise LLMError(
                f"API вернул HTTP {response.status_code}: {response.text[:300]}"
            )
        data = response.json()
        if data.get("model"):
            self.actual_model = data["model"]
        try:
            return data["choices"][0]["message"]["content"] or ""
        except (KeyError, IndexError, TypeError) as exc:
            raise LLMError(f"Неожиданный формат ответа API: {str(data)[:300]}") from exc


class ZaiCliProvider(BaseProvider):
    """Обёртка над локальным CLI `z-ai chat` (Node/Bun, среда разработки)."""

    name = "zai"
    TIMEOUT_SECONDS = 600

    def chat(self, system: str, user: str) -> str:
        with tempfile.TemporaryDirectory() as tmp_dir:
            out_path = Path(tmp_dir) / "response.json"
            command = ["z-ai", "chat", "-p", user, "-o", str(out_path)]
            if system:
                command += ["-s", system]
            try:
                proc = subprocess.run(
                    command, capture_output=True, text=True,
                    timeout=self.TIMEOUT_SECONDS,
                )
            except FileNotFoundError as exc:
                raise LLMError(
                    "CLI `z-ai` не найден в PATH. Установите z-ai CLI или выберите "
                    "другого провайдера (--provider gemini)."
                ) from exc
            except subprocess.TimeoutExpired as exc:
                raise LLMError("z-ai CLI не ответил за отведённое время.") from exc

            if not out_path.exists():
                raise LLMError(
                    f"z-ai CLI не вернул файл ответа. stderr: {proc.stderr[-400:]}"
                )
            try:
                data = json.loads(out_path.read_text(encoding="utf-8"))
            except json.JSONDecodeError as exc:
                raise LLMError("z-ai CLI вернул не-JSON ответ.") from exc

            if data.get("model"):
                self.actual_model = data["model"]
            try:
                content = data["choices"][0]["message"]["content"] or ""
            except (KeyError, IndexError, TypeError) as exc:
                raise LLMError(f"Неожиданный формат ответа z-ai CLI: {str(data)[:300]}") from exc
            if not content.strip():
                raise LLMError("Пустой ответ z-ai CLI.")
            return content


def get_provider(config) -> BaseProvider:
    """Создаёт провайдера по конфигурации."""
    if config.provider == "gemini":
        return GeminiProvider(config.model, config.gemini_api_key, config.temperature)
    if config.provider == "openai":
        return OpenAICompatibleProvider(
            config.model, config.openai_api_key, config.openai_base_url, config.temperature
        )
    if config.provider == "zai":
        return ZaiCliProvider(config.model)
    raise LLMError(f"Неизвестный провайдер: {config.provider}")


def chat_json(provider: BaseProvider, system: str, user: str, log, what: str = "",
              attempts: int = 3):
    """Обращение к модели с ожиданием JSON-ответа и повторами при сбое разбора."""
    error_note = ""
    for attempt in range(1, attempts + 1):
        prompt = user
        if error_note:
            prompt += (
                f"\n\nВНИМАНИЕ: предыдущий ответ не был принят (попытка {attempt}). "
                f"Причина: {error_note}. Верни только валидный JSON без пояснений и без "
                f"markdown-фенсов."
            )
        try:
            raw = provider.chat(system, prompt)
            return extract_json(raw)
        except LLMError as exc:
            error_note = str(exc)[:200]
            if attempt < attempts:
                log(f"    попытка {attempt}/{attempts} не удалась: {error_note}; повторяю...")
                time.sleep(2 * attempt)
    raise LLMError(
        f"Не удалось получить валидный JSON за {attempts} попыток "
        f"({what or 'без описания'}): {error_note}"
    )
