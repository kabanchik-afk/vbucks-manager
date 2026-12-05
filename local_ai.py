# -*- coding: utf-8 -*-
"""Small, local-only Ollama client used by V-Bucks Manager AI assistant."""
from __future__ import annotations

import json
import urllib.error
import urllib.parse
import urllib.request
from typing import Any


class OllamaError(RuntimeError):
    pass


class OllamaClient:
    def __init__(self, base_url: str = "http://127.0.0.1:11434", timeout: int = 240):
        self.base_url = self._validate_base_url(base_url)
        self.timeout = timeout

    @staticmethod
    def _validate_base_url(value: str) -> str:
        value = (value or "").strip().rstrip("/")
        parsed = urllib.parse.urlparse(value)
        if parsed.scheme != "http" or parsed.hostname not in {"127.0.0.1", "localhost", "::1"}:
            raise OllamaError("Для защиты данных Ollama должна быть доступна только локально: http://127.0.0.1:11434")
        if parsed.username or parsed.password or parsed.query or parsed.fragment or parsed.path not in ("", "/"):
            raise OllamaError("Укажи только локальный адрес Ollama, без логина, пароля, пути или параметров.")
        return value

    def _request(self, path: str, payload: dict[str, Any] | None = None) -> dict[str, Any]:
        url = f"{self.base_url}{path}"
        data = None if payload is None else json.dumps(payload, ensure_ascii=False).encode("utf-8")
        request = urllib.request.Request(
            url,
            data=data,
            headers={"Content-Type": "application/json"} if data is not None else {},
            method="GET" if data is None else "POST",
        )
        try:
            with urllib.request.urlopen(request, timeout=self.timeout) as response:
                raw = response.read()
        except urllib.error.HTTPError as exc:
            detail = exc.read(2000).decode("utf-8", errors="replace")
            raise OllamaError(f"Ollama вернула HTTP {exc.code}: {detail}") from exc
        except (urllib.error.URLError, TimeoutError, OSError) as exc:
            raise OllamaError(
                "Не удалось подключиться к Ollama. Проверь, что Ollama запущена и доступна по адресу "
                f"{self.base_url}. Подробности: {exc}"
            ) from exc
        try:
            result = json.loads(raw.decode("utf-8"))
        except (UnicodeDecodeError, json.JSONDecodeError) as exc:
            raise OllamaError("Ollama вернула некорректный JSON-ответ.") from exc
        if not isinstance(result, dict):
            raise OllamaError("Ollama вернула ответ неожиданного формата.")
        return result

    def list_models(self) -> list[str]:
        result = self._request("/api/tags")
        return [str(item.get("name", "")) for item in result.get("models", []) if item.get("name")]

    def chat(
        self,
        model: str,
        messages: list[dict[str, Any]],
        tools: list[dict[str, Any]] | None = None,
    ) -> dict[str, Any]:
        if not model.strip():
            raise OllamaError("Не указано название модели Ollama.")
        payload: dict[str, Any] = {
            "model": model.strip(),
            "messages": messages,
            "stream": False,
            "keep_alive": "10m",
            "options": {"temperature": 0.2},
        }
        if tools:
            payload["tools"] = tools
        return self._request("/api/chat", payload)