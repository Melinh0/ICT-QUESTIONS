from __future__ import annotations

import re
import unicodedata
from typing import Iterable, List

_WORD_RE = re.compile(r"[0-9A-Za-zÀ-ÿ_./\-]+")

_PT_HINTS = (
    "ção", "ções", "não", "você", "então", "através", "arquivo", "servidor",
    "configurar", "usuário", "senha", "comando", "porque", "também", "arquivos",
)
_EN_HINTS = ("the ", " is ", "with ", "that ", "from ", "file", "server", "which")

def normalize(text: str) -> str:
    if not text:
        return ""
    text = unicodedata.normalize("NFKC", text)
    text = text.replace("\u00ad", "").replace("\ufeff", "")
    text = re.sub(r"[\x00-\x08\x0b\x0c\x0e-\x1f]", "", text)
    return text

def collapse_whitespace(text: str) -> str:
    text = re.sub(r"[ \t]+", " ", text)
    text = re.sub(r"\n{3,}", "\n\n", text)
    return "\n".join(line.rstrip() for line in text.splitlines()).strip()

def words(text: str) -> List[str]:
    return [token.lower() for token in _WORD_RE.findall(text or "")]

def detect_language(text: str) -> str:
    sample = (text or "")[:4000].lower()
    if not sample.strip():
        return "en"
    pt = sum(sample.count(hint) for hint in _PT_HINTS)
    en = sum(sample.count(hint) for hint in _EN_HINTS)
    return "pt" if pt > en else "en"

def token_set(text: str) -> set:
    return {token for token in words(text) if len(token) > 2}

def snippet(text: str, limit: int = 220) -> str:
    clean = collapse_whitespace(normalize(text))
    if len(clean) <= limit:
        return clean
    cut = clean[:limit].rsplit(" ", 1)[0]
    return cut + "…"

def slugify(text: str, fallback: str = "doc") -> str:
    base = re.sub(r"[^a-z0-9]+", "-", (text or "").lower()).strip("-")
    return base[:80] or fallback

def overlap_score(query_tokens: Iterable[set], doc_tokens: set) -> float:
    tokens = set(query_tokens)
    if not tokens or not doc_tokens:
        return 0.0
    return len(tokens & doc_tokens) / len(tokens)

def split_sentences(text: str) -> List[str]:
    parts = re.split(r"(?<=[.!?])\s+(?=[A-ZÀ-Ý0-9•\-])", text or "")
    return [part.strip() for part in parts if part.strip()]
