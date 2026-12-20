from __future__ import annotations

import json
from typing import Any, Dict, Iterable, List, Optional, Generator

import requests

class OllamaUnavailable(RuntimeError):
    pass

class OllamaClient:
    def __init__(
        self,
        base_url: str = "http://127.0.0.1:11434",
        chat_model: str = "qwen2.5:3b-instruct",
        embedding_model: str = "nomic-embed-text",
        timeout: int = 180,
    ):
        self.base_url = base_url.rstrip("/")
        self.chat_model = chat_model
        self.embedding_model = embedding_model
        self.timeout = timeout
        self._session = requests.Session()

    def is_available(self, timeout: int = 3) -> bool:
        try:
            response = self._session.get(
                f"{self.base_url}/api/tags", timeout=timeout
            )
            return response.status_code == 200
        except requests.RequestException:
            return False

    def list_models(self) -> List[str]:
        try:
            response = self._session.get(f"{self.base_url}/api/tags", timeout=5)
            response.raise_for_status()
            return [m["name"] for m in response.json().get("models", [])]
        except (requests.RequestException, ValueError):
            return []

    def has_model(self, name: str) -> bool:
        wanted = self._model_key(name)
        return any(
            self._model_key(model) == wanted for model in self.list_models()
        )

    @staticmethod
    def _model_key(name: str) -> str:
        base = name.strip()
        if base.endswith(":latest"):
            base = base[: -len(":latest")]
        return base

    def chat(
        self,
        messages: List[Dict[str, str]],
        temperature: float = 0.2,
        top_p: float = 0.9,
        num_ctx: int = 8192,
        max_tokens: int = 700,
        keep_alive: str = "30m",
        stream: bool = False,
        model: Optional[str] = None,
    ) -> Any:
        payload = {
            "model": model or self.chat_model,
            "messages": messages,
            "stream": stream,
            "keep_alive": keep_alive,
            "options": {
                "temperature": temperature,
                "top_p": top_p,
                "num_ctx": num_ctx,
                "num_predict": max_tokens,
            },
        }
        try:
            response = self._session.post(
                f"{self.base_url}/api/chat",
                json=payload,
                timeout=self.timeout,
                stream=stream,
            )
            response.raise_for_status()
        except requests.RequestException as error:
            raise OllamaUnavailable(f"falha ao chamar o modelo local: {error}") from error

        if not stream:
            data = response.json()
            return data.get("message", {}).get("content", "")

        return self._stream_chat(response)

    @staticmethod
    def _stream_chat(response) -> Generator[str, None, None]:
        for line in response.iter_lines(decode_unicode=True):
            if not line:
                continue
            try:
                chunk = json.loads(line)
            except json.JSONDecodeError:
                continue
            piece = chunk.get("message", {}).get("content", "")
            if piece:
                yield piece
            if chunk.get("done"):
                break

    def generate(self, prompt: str, system: str = "", **options: Any) -> str:
        messages = []
        if system:
            messages.append({"role": "system", "content": system})
        messages.append({"role": "user", "content": prompt})
        return self.chat(messages, **options)

    def embed(self, texts: Iterable[str], model: Optional[str] = None) -> List[List[float]]:
        items = list(texts)
        if not items:
            return []
        model = model or self.embedding_model
        try:
            response = self._session.post(
                f"{self.base_url}/api/embed",
                json={"model": model, "input": items},
                timeout=self.timeout,
            )
            if response.status_code == 404:
                return [
                    self._embed_single(model, text) for text in items
                ]
            response.raise_for_status()
            data = response.json()
            vectors = data.get("embeddings") or []
            if len(vectors) != len(items):
                raise OllamaUnavailable(
                    "embedding incompleto: "
                    f"{len(vectors)}/{len(items)}"
                )
            return vectors
        except requests.RequestException as error:
            raise OllamaUnavailable(f"falha ao gerar embeddings: {error}") from error

    def _embed_single(self, model: str, text: str) -> List[float]:
        response = self._session.post(
            f"{self.base_url}/api/embeddings",
            json={"model": model, "prompt": text},
            timeout=self.timeout,
        )
        response.raise_for_status()
        return response.json().get("embedding", [])

    def embed_one(self, text: str, model: Optional[str] = None) -> List[float]:
        return self.embed([text], model=model)[0]
