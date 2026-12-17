from __future__ import annotations

import re
from dataclasses import dataclass, field
from typing import Dict, List, Optional

from core.textutil import normalize

_HEADING_RE = re.compile(
    r"^(?P<title>[A-ZÀ-Ý][^.!?]{2,70})$"
)

MAX_PARAGRAPH_CHARS = 3000

@dataclass
class Chunk:
    chunk_id: str
    doc_id: str
    text: str
    page_start: int
    page_end: int
    section: str = ""
    language: str = "en"
    meta: Dict[str, object] = field(default_factory=dict)

    def to_dict(self) -> dict:
        return {
            "chunk_id": self.chunk_id,
            "doc_id": self.doc_id,
            "text": self.text,
            "page_start": self.page_start,
            "page_end": self.page_end,
            "section": self.section,
            "language": self.language,
            "meta": self.meta,
        }

@dataclass
class Document:
    doc_id: str
    title: str
    source_file: str
    kind: str
    language: str
    tags: List[str] = field(default_factory=list)
    pages: List[str] = field(default_factory=list)
    sections: List[Dict[str, object]] = field(default_factory=list)
    meta: Dict[str, object] = field(default_factory=dict)

    @property
    def text(self) -> str:
        return "\n\n".join(self.pages)

    def to_dict(self) -> dict:
        return {
            "doc_id": self.doc_id,
            "title": self.title,
            "source_file": self.source_file,
            "kind": self.kind,
            "language": self.language,
            "tags": self.tags,
            "pages": self.pages,
            "sections": self.sections,
            "meta": self.meta,
        }

    @classmethod
    def from_dict(cls, data: dict) -> "Document":
        known = {k: data.get(k) for k in (
            "doc_id", "title", "source_file", "kind", "language", "tags",
            "pages", "sections", "meta")}
        return cls(**{k: v for k, v in known.items() if v is not None})

def chunk_document(
    doc: Document,
    chunk_chars: int = 1200,
    overlap: int = 160,
) -> List[Chunk]:
    chunks: List[Chunk] = []
    buffer: List[str] = []
    buffer_start_page = 1
    current_section = ""
    counter = 0

    def flush(end_page: int) -> None:
        nonlocal buffer, buffer_start_page, counter
        if not buffer:
            return
        text = normalize("\n\n".join(part for part in buffer if part.strip()))
        if not text.strip():
            buffer = []
            return
        counter += 1
        chunks.append(
            Chunk(
                chunk_id=f"{doc.doc_id}#c{counter:04d}",
                doc_id=doc.doc_id,
                text=text,
                page_start=buffer_start_page,
                page_end=max(end_page, buffer_start_page),
                section=current_section,
                language=doc.language,
                meta={
                    "title": doc.title,
                    "source_file": doc.source_file,
                    "tags": list(doc.tags),
                },
            )
        )
        tail = buffer[-1] if buffer else ""
        buffer = [tail] if tail and len(tail) < chunk_chars else []
        buffer_start_page = end_page
        if tail and buffer:
            counter += 0

    for page_number, page_text in enumerate(doc.pages, start=1):
        cleaned = _clean_page(page_text)
        if not cleaned:
            continue
        for paragraph in _paragraphs(cleaned):
            heading = _match_heading(paragraph)
            if heading:
                current_section = heading
            buffer.append(paragraph)
            joined = "\n\n".join(buffer)
            if len(joined) >= chunk_chars:
                flush(page_number)

    flush(max(len(doc.pages), 1))

    return [chunk for chunk in chunks if len(chunk.text) >= 80]

def _clean_page(text: str) -> str:
    text = normalize(text or "")
    kept: List[str] = []
    for line in text.splitlines():
        stripped = line.strip()
        if stripped:
            if (
                re.match(r"^\d{1,3}$", stripped)
                or "Huawei Confidential" in stripped
                or "Confidencial da Huawei" in stripped
                or "Machine Translated by Google" in stripped
            ):
                continue
            kept.append(stripped)
        elif kept and kept[-1] != "":
            kept.append("")
    return "\n".join(kept)

def _paragraphs(cleaned: str) -> List[str]:
    parts = [part.strip() for part in re.split(r"\n\s*\n", cleaned) if part.strip()]
    split: List[str] = []
    for part in parts:
        if len(part) <= MAX_PARAGRAPH_CHARS:
            split.append(part)
            continue
        pieces = re.split(r"(?<=[.;:])\s+", part)
        current = ""
        for piece in pieces:
            if len(piece) > MAX_PARAGRAPH_CHARS:
                words = piece.split(" ")
                for word in words:
                    if len(current) + len(word) + 1 > MAX_PARAGRAPH_CHARS:
                        if current:
                            split.append(current)
                        current = word
                    else:
                        current = f"{current} {word}".strip()
                continue
            if len(current) + len(piece) + 1 > MAX_PARAGRAPH_CHARS:
                split.append(current)
                current = piece
            else:
                current = f"{current} {piece}".strip()
        if current:
            split.append(current)
    return split

def _match_heading(paragraph: str) -> Optional[str]:
    if len(paragraph) > 90 or "\n" in paragraph:
        return None
    match = _HEADING_RE.match(paragraph.strip())
    if match and len(match.group("title").split()) <= 12:
        return match.group("title").strip()
    return None
