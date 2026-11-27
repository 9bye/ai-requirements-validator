"""Слой обращения к LLM: мульти-провайдер.

Поддерживаются:
- gemini  — Google Gemini (бесплатный ключ из Google AI Studio);
- openai  — любой OpenAI-совместимый API (OpenAI, vLLM, Ollama и т.п.);
- zai     — обёртка над локальным CLI `z-ai chat` (используется для прогонов
  в среде разработки; модель фиксируется по фактическому ответу).

Все HTTP-провайдеры повторяют запросы при сетевых сбоях и кодах 429/5xx
с экспоненциальной паузой и учётом заголовка Retry-After.
"""
from __future__ import annotations

import hashlib
import json
import os
import random
import subprocess
import tempfile
import time
from pathlib import Path

import httpx


class LLMError(RuntimeError):
    """Ошибка обращения к LLM или разбора ответа."""


_JSON_DECODER = json.JSONDecoder()

# Коды, при которых запрос стоит повторить с паузой (рейт-лимиты и сбои сервера)
RETRYABLE_STATUS = {429, 500, 502, 503, 504}
MAX_HTTP_ATTEMPTS = 4


def _retry_delay(attempt: int, response: httpx.Response | None = None) -> float:
    """Пауза перед повтором: экспоненциальная с джиттером, не меньше Retry-After."""
    delay = 2.0 * (2 ** (attempt - 1))  # 2, 4, 8, ... секунд
    if response is not None:
        retry_after = response.headers.get("Retry-After", "")
        if retry_after:
            try:
                delay = max(delay, min(float(retry_after), 120.0))
            except ValueError:
                pass
    return delay + random.uniform(0, 0.5 * delay)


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

    def __init__(self, model: str, temperature: float | None = None) -> None:
        self.model = model
        self.temperature = temperature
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
        # У моделей 2.5 размер ответа включает «мыслительные» токены, поэтому
        # лимит увеличен, чтобы JSON не обрывался на середине.
        self.max_output_tokens = 32768 if "2.5" in self.model else 8192

    def chat(self, system: str, user: str) -> str:
        url = self.API_URL.format(model=self.model)
        payload = {
            "system_instruction": {"parts": [{"text": system}]},
            "contents": [{"role": "user", "parts": [{"text": user}]}],
            "generationConfig": {
                "temperature": self.temperature,
                "maxOutputTokens": self.max_output_tokens,
                "responseMimeType": "application/json",
            },
        }
        data: dict | None = None
        last_response: httpx.Response | None = None
        for attempt in range(1, MAX_HTTP_ATTEMPTS + 1):
            try:
                response = httpx.post(
                    url, params={"key": self.api_key}, json=payload, timeout=180
                )
            except httpx.HTTPError as exc:
                if attempt < MAX_HTTP_ATTEMPTS:
                    time.sleep(_retry_delay(attempt))
                    continue
                raise LLMError(
                    f"Сетевая ошибка при обращении к Gemini после "
                    f"{MAX_HTTP_ATTEMPTS} попыток: {exc}"
                ) from exc
            last_response = response
            if response.status_code in RETRYABLE_STATUS:
                if attempt < MAX_HTTP_ATTEMPTS:
                    time.sleep(_retry_delay(attempt, response))
                    continue
                break
            if response.status_code != 200:
                raise LLMError(
                    f"Gemini вернул HTTP {response.status_code}: {response.text[:300]}"
                )
            data = response.json()
            break

        if data is None:
            status = last_response.status_code if last_response is not None else "—"
            body = last_response.text[:300] if last_response is not None else ""
            raise LLMError(
                f"Gemini не ответил валидным ответом за {MAX_HTTP_ATTEMPTS} попыток "
                f"(последний HTTP {status}): {body}"
            )

        # Фактическая версия модели может отличаться от запрошенной — фиксируем её.
        model_version = data.get("modelVersion")
        if model_version:
            self.actual_model = str(model_version)

        try:
            candidate = data["candidates"][0]
            text = candidate["content"]["parts"][0]["text"]
        except (KeyError, IndexError, TypeError) as exc:
            block_reason = data.get("promptFeedback", {}).get("blockReason")
            if block_reason:
                raise LLMError(f"Gemini заблокировал запрос: {block_reason}") from exc
            raise LLMError(f"Неожиданный формат ответа Gemini: {str(data)[:300]}") from exc
        finish_reason = candidate.get("finishReason", "")
        if finish_reason == "SAFETY":
            raise LLMError("Gemini остановил генерацию по фильтру SAFETY")
        return text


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
        self.json_mode = True  # отключается, если сервер не поддерживает response_format

    def chat(self, system: str, user: str) -> str:
        url = f"{self.base_url}/chat/completions"
        headers = {"Authorization": f"Bearer {self.api_key}"}

        def build_payload(use_json_mode: bool) -> dict:
            payload = {
                "model": self.model,
                "messages": [
                    {"role": "system", "content": system},
                    {"role": "user", "content": user},
                ],
                "temperature": self.temperature,
            }
            if use_json_mode:
                payload["response_format"] = {"type": "json_object"}
            return payload

        data: dict | None = None
        last_response: httpx.Response | None = None
        attempt = 1
        while attempt <= MAX_HTTP_ATTEMPTS:
            try:
                response = httpx.post(
                    url, headers=headers, json=build_payload(self.json_mode), timeout=180
                )
            except httpx.HTTPError as exc:
                if attempt < MAX_HTTP_ATTEMPTS:
                    time.sleep(_retry_delay(attempt))
                    attempt += 1
                    continue
                raise LLMError(
                    f"Сетевая ошибка при обращении к {self.base_url} после "
                    f"{MAX_HTTP_ATTEMPTS} попыток: {exc}"
                ) from exc
            last_response = response
            # Сервер не поддерживает JSON-режим — повторяем без response_format.
            if (response.status_code == 400 and self.json_mode
                    and "response_format" in response.text):
                self.json_mode = False
                continue
            if response.status_code in RETRYABLE_STATUS:
                if attempt < MAX_HTTP_ATTEMPTS:
                    time.sleep(_retry_delay(attempt, response))
                    attempt += 1
                    continue
                break
            if response.status_code != 200:
                raise LLMError(
                    f"API вернул HTTP {response.status_code}: {response.text[:300]}"
                )
            data = response.json()
            break

        if data is None:
            status = last_response.status_code if last_response is not None else "—"
            body = last_response.text[:300] if last_response is not None else ""
            raise LLMError(
                f"API {self.base_url} не ответил валидным ответом за "
                f"{MAX_HTTP_ATTEMPTS} попыток (последний HTTP {status}): {body}"
            )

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
        return ZaiCliProvider(config.model, config.temperature)
    raise LLMError(f"Неизвестный провайдер: {config.provider}")


def cache_key(provider: BaseProvider, system: str, user: str) -> str:
    """Хеш параметров запроса без ключей доступа."""
    request = [provider.name, provider.model, provider.temperature, system, user]
    serialized = json.dumps(request, ensure_ascii=False, separators=(",", ":"))
    return hashlib.sha256(serialized.encode("utf-8")).hexdigest()


class LLMCache:
    """Хранит успешно разобранные ответы по хешу запроса."""

    def __init__(self, directory: Path | str) -> None:
        self.directory = Path(directory)
        self.directory.mkdir(parents=True, exist_ok=True)

    def load(self, key: str) -> dict | None:
        try:
            entry = json.loads((self.directory / f"{key}.json").read_text(encoding="utf-8"))
        except (OSError, ValueError):
            return None
        if isinstance(entry, dict) and "payload" in entry and isinstance(entry.get("model"), str):
            return entry
        return None

    def save(self, key: str, payload, model: str) -> None:
        temp_path = None
        try:
            with tempfile.NamedTemporaryFile(
                mode="w", encoding="utf-8", dir=self.directory, delete=False
            ) as temp:
                temp_path = Path(temp.name)
                json.dump({"payload": payload, "model": model}, temp, ensure_ascii=False)
            os.replace(temp_path, self.directory / f"{key}.json")
        finally:
            if temp_path is not None:
                temp_path.unlink(missing_ok=True)


def chat_json(provider: BaseProvider, system: str, user: str, log, what: str = "",
              attempts: int = 4, *, cache: LLMCache | None = None):
    """Обращение к модели с ожиданием JSON-ответа и повторами при сбое разбора."""
    if cache is not None:
        key = cache_key(provider, system, user)
        entry = cache.load(key)
        if entry is not None:
            provider.actual_model = entry["model"]
            log(f"    ответ «{what or 'LLM'}» восстановлен из кэша")
            return entry["payload"]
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
            payload = extract_json(raw)
            if cache is not None:
                cache.save(key, payload, provider.actual_model)
            return payload
        except LLMError as exc:
            error_note = str(exc)[:200]
            if attempt < attempts:
                pause = min(2.0 * (2 ** (attempt - 1)), 30.0)
                log(f"    попытка {attempt}/{attempts} не удалась: {error_note}; "
                    f"повторяю через {pause:.0f} с...")
                time.sleep(pause)
    raise LLMError(
        f"Не удалось получить валидный JSON за {attempts} попыток "
        f"({what or 'без описания'}): {error_note}"
    )
