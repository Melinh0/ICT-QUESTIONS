from __future__ import annotations

from dataclasses import dataclass, field
from typing import Dict, List, Optional

@dataclass
class Alternative:
    letter: str
    text: str
    is_correct: bool = False

@dataclass
class Question:
    id: int
    text_en: str
    alternatives: Dict[str, Alternative] = field(default_factory=dict)
    correct_answer: Optional[str] = None
    explanation: str = ""
    level: str = ""
    track: str = ""
    has_answer: bool = False
    has_multiple_answers: bool = False
    weight: str = "1.00"

    checked: bool = False
    was_correct: Optional[bool] = None

    @property
    def text_pt(self) -> str:
        return self.explanation

    def letters(self) -> List[str]:
        return [chr(65 + i) for i in range(len(self.alternatives))]

    def as_dict(self) -> dict:
        return {
            "id": self.id,
            "text": self.text_en,
            "alternatives": {k: v.text for k, v in self.alternatives.items()},
            "correct_answer": self.correct_answer,
            "explanation": self.explanation,
            "level": self.level,
            "track": self.track,
            "has_answer": self.has_answer,
        }

@dataclass
class Citation:
    ref: int
    doc_id: str
    title: str
    source_file: str
    page_start: int
    page_end: int
    language: str
    snippet: str
    score: float = 0.0

    def label(self) -> str:
        pages = (
            f"p. {self.page_start}"
            if self.page_start == self.page_end
            else f"pp. {self.page_start}-{self.page_end}"
        )
        return f"[{self.ref}] {self.title} — {pages}"

    def short_label(self) -> str:
        return f"[{self.ref}] {self.title}"

@dataclass
class RetrievalResult:
    query: str
    chunks: List[dict] = field(default_factory=list)
    citations: List[Citation] = field(default_factory=list)
    graph_facts: List[str] = field(default_factory=list)
    from_cache: bool = False
    cached_answer: Optional[str] = None

    @property
    def has_context(self) -> bool:
        return bool(self.chunks) or bool(self.graph_facts)
