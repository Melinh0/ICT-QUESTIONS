from __future__ import annotations

import json
import math
import time
from pathlib import Path
from typing import Any, Callable, Dict, List, Optional, Sequence

import numpy as np

from core.config import Settings

from .chunking import Document, chunk_document
from .ollama_client import OllamaUnavailable

INDEX_NAME = "index.json"
MATRIX_NAME = "matrix.npy"
CHUNKS_NAME = "chunks.jsonl"

BATCH = 16

class VectorStore:
    def __init__(
        self,
        directory: Path,
        embedder: Optional[Any] = None,
        embedding_model: str = "nomic-embed-text",
    ):
        self.directory = Path(directory)
        self.embedder = embedder
        self.embedding_model = embedding_model
        self.matrix: Optional[np.ndarray] = None
        self.chunks: List[dict] = []
        self.meta: Dict[str, Any] = {}
        self._token_cache: List[set] = []

    def paths(self) -> Dict[str, Path]:
        return {
            "index": self.directory / INDEX_NAME,
            "matrix": self.directory / MATRIX_NAME,
            "chunks": self.directory / CHUNKS_NAME,
        }

    def is_ready(self) -> bool:
        paths = self.paths()
        return paths["index"].exists() and paths["matrix"].exists() and paths["chunks"].exists()

    def save(self) -> None:
        if self.matrix is None:
            raise RuntimeError("nada para salvar: construa o índice primeiro")
        self.directory.mkdir(parents=True, exist_ok=True)
        np.save(self.paths()["matrix"], self.matrix)
        with open(self.paths()["chunks"], "w", encoding="utf-8") as handle:
            for chunk in self.chunks:
                handle.write(json.dumps(chunk, ensure_ascii=False) + "\n")
        with open(self.paths()["index"], "w", encoding="utf-8") as handle:
            json.dump(self.meta, handle, ensure_ascii=False, indent=2)

    def load(self) -> bool:
        paths = self.paths()
        if not self.is_ready():
            return False
        try:
            with open(paths["index"], encoding="utf-8") as handle:
                self.meta = json.load(handle)
            self.matrix = np.load(paths["matrix"])
            with open(paths["chunks"], encoding="utf-8") as handle:
                self.chunks = [json.loads(line) for line in handle if line.strip()]
            self.embedding_model = self.meta.get("model", self.embedding_model)
            self._token_cache = [set()] * len(self.chunks)
            return True
        except (OSError, ValueError) as error:
            print(f"[vectorstore] índice corrompido ({error}); reconstrua o índice")
            return False

    def build(
        self,
        docs: Sequence[Document],
        chunk_chars: int = 1200,
        overlap: int = 160,
        progress: Optional[Callable[[int, int, str], None]] = None,
    ) -> Dict[str, Any]:
        started = time.time()
        chunks = []
        for doc in docs:
            chunks.extend(chunk_document(doc, chunk_chars=chunk_chars, overlap=overlap))
        if not chunks:
            raise ValueError("nenhum chunk gerado: verifique os documentos extraídos")

        if progress:
            progress(0, len(chunks), "gerando embeddings")
        if self.embedder is None:
            from .embeddings import create_embedder

            self.embedder = create_embedder(Settings.load())

        vectors: List[List[float]] = []
        for start in range(0, len(chunks), BATCH):
            batch = chunks[start:start + BATCH]
            texts = [chunk.text for chunk in batch]
            vectors.extend(self.embedder.embed(texts))
            if progress:
                progress(min(start + BATCH, len(chunks)), len(chunks), "embeddings")

        matrix = np.asarray(vectors, dtype=np.float32)
        norms = np.linalg.norm(matrix, axis=1, keepdims=True)
        norms[norms == 0] = 1.0
        matrix = matrix / norms

        self.matrix = matrix
        self.chunks = [chunk.to_dict() for chunk in chunks]
        self.embedding_model = getattr(self.embedder, "name", self.embedding_model)
        self.meta = {
            "model": self.embedding_model,
            "dim": int(matrix.shape[1]),
            "count": int(matrix.shape[0]),
            "documents": [
                {
                    "doc_id": doc.doc_id,
                    "title": doc.title,
                    "language": doc.language,
                    "tags": doc.tags,
                    "pages": len(doc.pages),
                }
                for doc in docs
            ],
            "built_at": time.strftime("%Y-%m-%dT%H:%M:%S"),
            "elapsed_seconds": round(time.time() - started, 1),
        }
        self.save()
        return self.meta

    def _tokens_at(self, position: int) -> set:
        if position >= len(self._token_cache):
            self._token_cache.extend([set()] * (position - len(self._token_cache) + 1))
        cached = self._token_cache[position]
        if cached:
            return cached
        text = self.chunks[position].get("text", "") if position < len(self.chunks) else ""
        tokens = {token for token in text.lower().split() if len(token) > 2}
        self._token_cache[position] = tokens
        return tokens

    def search(
        self,
        query: str,
        top_k: int = 6,
        min_score: float = 0.0,
        hybrid: bool = True,
        language: Optional[str] = None,
        tags: Optional[Sequence[str]] = None,
    ) -> List[dict]:
        if self.matrix is None or not self.chunks:
            if not self.load():
                return []
        if self.matrix is None:
            return []
        if not query or not query.strip():
            return []

        if self.embedder is None:
            from .embeddings import create_embedder

            self.embedder = create_embedder(Settings.load())
        try:
            query_vector = np.asarray(
                self.embedder.embed_one(query), dtype=np.float32
            )
        except (OllamaUnavailable, RuntimeError, ValueError):
            return []
        norm = float(np.linalg.norm(query_vector))
        if norm:
            query_vector = query_vector / norm

        scores = self.matrix @ query_vector
        if language or tags:
            mask = np.array(
                [
                    (not language or chunk.get("language") == language)
                    and (not tags or set(tags) & set(chunk.get("meta", {}).get("tags", [])))
                    for chunk in self.chunks
                ],
                dtype=bool,
            )
            scores = np.where(mask, scores, -1.0)

        if hybrid:
            query_tokens = {t for t in query.lower().split() if len(t) > 2}
            if query_tokens:
                lexical = np.array(
                    [
                        len(query_tokens & self._tokens_at(int(position)))
                        / len(query_tokens)
                        for position in range(len(self.chunks))
                    ],
                    dtype=np.float32,
                )
                scores = 0.72 * scores + 0.28 * lexical

        order = np.argsort(-scores)[: max(top_k * 3, top_k)]
        limit = math.ceil(len(self.chunks) * 0.35) or len(self.chunks)
        results: List[dict] = []
        for position in order[:limit]:
            score = float(scores[position])
            if score < min_score:
                continue
            chunk = dict(self.chunks[position])
            chunk["score"] = round(score, 4)
            results.append(chunk)
            if len(results) >= top_k:
                break
        return results

    def stats(self) -> Dict[str, Any]:
        if not self.is_ready():
            return {"ready": False}
        if self.matrix is None:
            self.load()
        languages: Dict[str, int] = {}
        docs = set()
        for chunk in self.chunks:
            languages[chunk.get("language", "?")] = (
                languages.get(chunk.get("language", "?"), 0) + 1
            )
            docs.add(chunk.get("doc_id"))
        return {
            "ready": True,
            "chunks": len(self.chunks),
            "documents": len(docs),
            "dim": self.meta.get("dim"),
            "model": self.meta.get("model"),
            "languages": languages,
            "built_at": self.meta.get("built_at"),
        }
