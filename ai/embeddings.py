"""Backends de embeddings (locais).

Dois provedores intercambiáveis, escolhidos por ``model.embedding_provider``:

- ``ollama``   — ``nomic-embed-text`` (768 dims, multilíngue). Sem instalação
  extra, porém lento em CPU (~8 s por texto curto).
- ``sentence`` — ``sentence-transformers`` com um modelo pequeno local
  (multilíngue). Muito mais rápido em CPU e sem custo de RAM do servidor;
  requer ``pip install sentence-transformers``.

O índice vetorial guarda a dimensão usada; os dois provedores não são
intercambiáveis em um mesmo índice — trocar de provedor exige reconstruir.
"""

from __future__ import annotations

from typing import Any, List, Optional, Protocol

from core.config import Settings


class Embedder(Protocol):
    dimension: int
    name: str

    def embed(self, texts: List[str]) -> List[List[float]]:
        ...

    def embed_one(self, text: str) -> List[float]:
        ...


class OllamaEmbedder:
    def __init__(self, model: str, base_url: str = "http://127.0.0.1:11434",
                 timeout: int = 180, batch_size: int = 16):
        from .ollama_client import OllamaClient

        self.name = model
        self.dimension = 768
        self.batch_size = batch_size
        self.client = OllamaClient(
            base_url=base_url, embedding_model=model, timeout=timeout
        )

    def embed(self, texts: List[str]) -> List[List[float]]:
        vectors: List[List[float]] = []
        for start in range(0, len(texts), self.batch_size):
            vectors.extend(
                self.client.embed(texts[start:start + self.batch_size])
            )
        return vectors

    def embed_one(self, text: str) -> List[float]:
        return self.client.embed_one(text)


class SentenceEmbedder:
    def __init__(
        self,
        model: str = "paraphrase-multilingual-MiniLM-L12-v2",
        batch_size: int = 32,
        device: Optional[str] = None,
    ):
        from sentence_transformers import SentenceTransformer

        self.name = model
        self.batch_size = max(1, batch_size)
        self.model = SentenceTransformer(model, device=device)
        dimension = getattr(
            self.model, "get_embedding_dimension", None
        ) or self.model.get_sentence_embedding_dimension
        self.dimension = int(dimension())

    def embed(self, texts: List[str]) -> List[List[float]]:
        vectors = self.model.encode(
            list(texts),
            batch_size=self.batch_size,
            show_progress_bar=False,
            normalize_embeddings=True,
            convert_to_numpy=True,
        )
        return [list(map(float, row)) for row in vectors]

    def embed_one(self, text: str) -> List[float]:
        vector = self.model.encode(
            [text],
            show_progress_bar=False,
            normalize_embeddings=True,
            convert_to_numpy=True,
        )[0]
        return list(map(float, vector))


def create_embedder(settings: Settings) -> Embedder:
    provider = str(settings.get("model.embedding_provider", "sentence")).lower()
    if provider == "ollama":
        return OllamaEmbedder(
            model=str(settings.get("model.embedding_model", "nomic-embed-text")),
            base_url=str(settings.get("model.base_url", "http://127.0.0.1:11434")),
            timeout=int(settings.get("model.timeout", 180)),
            batch_size=int(settings.get("model.embedding_batch", 16)),
        )
    return SentenceEmbedder(
        model=str(
            settings.get(
                "model.embedding_model_sentence",
                "paraphrase-multilingual-MiniLM-L12-v2",
            )
        ),
        batch_size=int(settings.get("model.embedding_batch", 32)),
    )


def embedder_available(settings: Settings) -> bool:
    provider = str(settings.get("model.embedding_provider", "sentence")).lower()
    try:
        if provider == "ollama":
            from .ollama_client import OllamaClient

            client = OllamaClient(
                base_url=settings.get("model.base_url"),
                embedding_model=settings.get("model.embedding_model"),
            )
            return client.is_available() and client.has_model(
                settings.get("model.embedding_model")
            )
        import sentence_transformers  # noqa: F401

        return True
    except Exception:
        return False