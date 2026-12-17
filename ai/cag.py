from __future__ import annotations

import json
import sqlite3
import struct
import time
from pathlib import Path
from typing import Any, Dict, List, Optional, Tuple

import numpy as np

from .ollama_client import OllamaClient, OllamaUnavailable

SCHEMA = """
CREATE TABLE IF NOT EXISTS responses (
    id INTEGER PRIMARY KEY AUTOINCREMENT,
    query TEXT NOT NULL,
    lang TEXT,
    model TEXT,
    answer TEXT NOT NULL,
    embedding BLOB,
    hits INTEGER DEFAULT 0,
    created REAL,
    last_used REAL
);
CREATE INDEX IF NOT EXISTS idx_responses_created ON responses(created);
"""

def _pack(vector: np.ndarray) -> bytes:
    return struct.pack(f"{len(vector)}f", *[float(x) for x in vector])

def _unpack(blob: bytes) -> np.ndarray:
    if not blob:
        return np.zeros(0, dtype=np.float32)
    count = len(blob) // 4
    return np.array(struct.unpack(f"{count}f", blob), dtype=np.float32)

class ResponseCache:
    def __init__(
        self,
        db_path: Path,
        client: OllamaClient,
        similarity: float = 0.93,
        max_entries: int = 4000,
        ttl_days: int = 90,
        enabled: bool = True,
    ):
        self.db_path = Path(db_path)
        self.client = client
        self.similarity = similarity
        self.max_entries = max_entries
        self.ttl_seconds = ttl_days * 86400
        self.enabled = enabled
        self._conn: Optional[sqlite3.Connection] = None

    def _connect(self) -> sqlite3.Connection:
        if self._conn is None:
            self.db_path.parent.mkdir(parents=True, exist_ok=True)
            self._conn = sqlite3.connect(str(self.db_path))
            self._conn.executescript(SCHEMA)
        return self._conn

    def close(self) -> None:
        if self._conn is not None:
            self._conn.close()
            self._conn = None

    def lookup(self, query: str, lang: str = "") -> Optional[Tuple[str, float, int]]:
        if not self.enabled or not query.strip():
            return None
        try:
            conn = self._connect()
            rows = conn.execute(
                "SELECT id, query, answer, embedding, hits, created FROM responses"
                " ORDER BY created DESC LIMIT ?",
                (self.max_entries,),
            ).fetchall()
        except sqlite3.Error:
            return None
        if not rows:
            return None

        try:
            vector = np.asarray(self.client.embed_one(query), dtype=np.float32)
        except OllamaUnavailable:
            return None
        norm = float(np.linalg.norm(vector))
        if norm:
            vector = vector / norm

        best: Optional[Tuple[str, float, int]] = None
        best_score = 0.0
        now = time.time()
        for row_id, _q, answer, blob, hits, created in rows:
            if self.ttl_seconds and now - (created or 0) > self.ttl_seconds:
                continue
            stored = _unpack(blob)
            if stored.size != vector.size:
                continue
            stored_norm = float(np.linalg.norm(stored))
            if not stored_norm:
                continue
            score = float(np.dot(stored / stored_norm, vector))
            if score > best_score:
                best_score = score
                best = (answer, score, row_id)

        if best and best_score >= self.similarity:
            try:
                conn.execute(
                    "UPDATE responses SET hits = ?, last_used = ? WHERE id = ?",
                    ((best[2] and hits + 1) or 1, now, best[2]),
                )
                conn.commit()
            except sqlite3.Error:
                pass
            return best[0], best_score, best[2]
        return None

    def store(self, query: str, answer: str, lang: str = "", model: str = "") -> None:
        if not self.enabled or not answer.strip():
            return
        try:
            vector = np.asarray(self.client.embed_one(query), dtype=np.float32)
        except OllamaUnavailable:
            return
        try:
            conn = self._connect()
            conn.execute(
                "INSERT INTO responses (query, lang, model, answer, embedding, created, last_used)"
                " VALUES (?, ?, ?, ?, ?, ?, ?)",
                (query, lang, model, answer, _pack(vector), time.time(), time.time()),
            )
            count = conn.execute("SELECT COUNT(*) FROM responses").fetchone()[0]
            if count > self.max_entries:
                excess = count - self.max_entries
                conn.execute(
                    "DELETE FROM responses WHERE id IN ("
                    " SELECT id FROM responses ORDER BY hits ASC, created ASC LIMIT ?)",
                    (excess,),
                )
            conn.commit()
        except sqlite3.Error as error:
            print(f"[cag] falha ao gravar cache: {error}")

    def stats(self) -> Dict[str, Any]:
        try:
            conn = self._connect()
            total, hits = conn.execute(
                "SELECT COUNT(*), COALESCE(SUM(hits), 0) FROM responses"
            ).fetchone()
            return {"entries": total, "reuse_hits": hits, "path": str(self.db_path)}
        except sqlite3.Error:
            return {"entries": 0, "reuse_hits": 0, "path": str(self.db_path)}

    def clear(self) -> None:
        try:
            conn = self._connect()
            conn.execute("DELETE FROM responses")
            conn.commit()
        except sqlite3.Error:
            pass

class PrefixFreezer:
    def __init__(self, enabled: bool = True):
        self.enabled = enabled
        self._system = ""
        self._version = 0

    def system_message(self, instructions: str) -> Dict[str, str]:
        if not self.enabled or instructions != self._system:
            self._system = instructions
            self._version += 1
        return {"role": "system", "content": self._system}

    @property
    def version(self) -> int:
        return self._version

class QuestionContextCache:
    def __init__(self, path: Path):
        self.path = Path(path)
        self.data: Dict[str, Any] = {}
        if self.path.exists():
            try:
                self.data = json.loads(self.path.read_text(encoding="utf-8"))
            except (OSError, ValueError):
                self.data = {}

    def get(self, question_id: int) -> Optional[dict]:
        return self.data.get(str(question_id))

    def set(self, question_id: int, payload: dict) -> None:
        self.data[str(question_id)] = payload

    def save(self) -> None:
        self.path.parent.mkdir(parents=True, exist_ok=True)
        self.path.write_text(
            json.dumps(self.data, ensure_ascii=False, indent=1), encoding="utf-8"
        )

    def __len__(self) -> int:
        return len(self.data)
