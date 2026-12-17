from __future__ import annotations

import re
import time
from pathlib import Path
from typing import Any, Callable, Dict, List, Optional, Sequence

from core.config import Settings
from core.models import Citation, Question, RetrievalResult
from core.textutil import snippet

from . import cag as cag_module
from . import kag as kag_module
from .embeddings import create_embedder
from .ollama_client import OllamaClient, OllamaUnavailable
from .prompts import build_messages
from .vectorstore import VectorStore

class RAGPipeline:
    def __init__(self, settings: Optional[Settings] = None):
        self.settings = settings or Settings.load()
        model_conf = self.settings.section("model")

        self.client = OllamaClient(
            base_url=model_conf.get("base_url", "http://127.0.0.1:11434"),
            chat_model=model_conf.get("chat_model", "qwen2.5:3b-instruct"),
            embedding_model=model_conf.get("embedding_model", "nomic-embed-text"),
            timeout=int(model_conf.get("timeout", 180)),
        )

        rag_conf = self.settings.section("rag")
        self.embedder = create_embedder(self.settings)
        self.store = VectorStore(
            directory=self.settings.path("data.vectorstore"),
            embedder=self.embedder,
            embedding_model=model_conf.get("embedding_model", "nomic-embed-text"),
        )

        self.graph = kag_module.KnowledgeGraph(
            path=self.settings.path("data.knowledge"), client=self.client
        )

        cag_conf = self.settings.section("cag")
        self.cache = cag_module.ResponseCache(
            db_path=self.settings.path("cag.db"),
            client=self.client,
            similarity=float(cag_conf.get("similarity", 0.93)),
            max_entries=int(cag_conf.get("max_entries", 4000)),
            ttl_days=int(cag_conf.get("ttl_days", 90)),
            enabled=bool(cag_conf.get("enabled", True)),
        )
        self.freezer = cag_module.PrefixFreezer(
            enabled=bool(cag_conf.get("prefix_freeze", True))
        )
        self.question_cache = cag_module.QuestionContextCache(
            self.settings.path("data.cache") / "questions_cache.json"
        )

        self.rag_conf = rag_conf
        self.kag_conf = self.settings.section("kag")
        self.model_conf = model_conf

    def model_available(self) -> bool:
        if not self.model_conf.get("enabled", True):
            return False
        if self.model_conf.get("provider") != "ollama":
            return False
        if not self.client.is_available():
            return False
        return self.client.has_model(self.model_conf.get("chat_model"))

    def embeddings_available(self) -> bool:
        from .embeddings import embedder_available

        return embedder_available(self.settings)

    def health(self) -> Dict[str, Any]:
        return {
            "ollama": self.client.is_available(),
            "chat_model": self.model_conf.get("chat_model"),
            "chat_model_ready": self.client.has_model(
                self.model_conf.get("chat_model")
            ),
            "embedding_model": getattr(self.embedder, "name", ""),
            "embedding_provider": self.model_conf.get("embedding_provider"),
            "embedding_model_ready": self.embeddings_available(),
            "vectorstore": self.store.stats(),
            "graph": self.graph.stats(),
            "cache": self.cache.stats(),
            "precomputed_questions": len(self.question_cache),
        }

    def is_ready(self) -> bool:
        if self.store.matrix is not None and self.store.chunks:
            return True
        if not self.store.is_ready():
            return False
        self.store.load()
        return bool(self.store.chunks)

    def _query_text(self, question: Question) -> str:
        parts = [question.text_en]
        parts.extend(alt.text for alt in question.alternatives.values())
        return "\n".join(parts)

    def retrieve(
        self,
        question: Question,
        top_k: Optional[int] = None,
        use_cache: bool = True,
    ) -> RetrievalResult:
        top_k = top_k or int(self.rag_conf.get("top_k", 6))
        cached = (
            self.question_cache.get(question.id)
            if use_cache and self.settings.section("cag").get(
                "precompute_questions", True
            )
            else None
        )
        if cached:
            result = RetrievalResult(query=cached.get("query", ""))
            result.chunks = cached.get("chunks", [])
            result.citations = [
                Citation(**item) for item in cached.get("citations", [])
            ]
            result.graph_facts = cached.get("graph_facts", [])
            result.from_cache = True
            return result

        query = self._query_text(question)
        result = RetrievalResult(query=query)

        if self.rag_conf.get("enabled", True) and self.is_ready():
            chunks = self.store.search(
                query,
                top_k=top_k,
                min_score=float(self.rag_conf.get("min_score", 0.18)),
                hybrid=bool(self.rag_conf.get("hybrid", True)),
            )
            result.chunks = chunks

        if self.kag_conf.get("enabled", True):
            facts = self.graph.facts_for(
                query,
                language="pt",
                max_hops=int(self.kag_conf.get("max_hops", 2)),
                max_facts=int(self.kag_conf.get("max_facts", 12)),
            )
            result.graph_facts = facts

        result.citations = self._citations(result.chunks)
        return result

    @staticmethod
    def _citations(chunks: Sequence[dict]) -> List[Citation]:
        citations: List[Citation] = []
        for position, chunk in enumerate(chunks, start=1):
            meta = chunk.get("meta", {})
            citations.append(
                Citation(
                    ref=position,
                    doc_id=chunk.get("doc_id", ""),
                    title=meta.get("title", chunk.get("doc_id", "")),
                    source_file=meta.get("source_file", ""),
                    page_start=int(chunk.get("page_start", 1)),
                    page_end=int(chunk.get("page_end", chunk.get("page_start", 1))),
                    language=chunk.get("language", "en"),
                    snippet=snippet(chunk.get("text", "")),
                    score=float(chunk.get("score", 0.0)),
                )
            )
        return citations

    def answer_language(self) -> str:
        configured = self.model_conf.get("response_language", "auto")
        if configured in ("pt", "en"):
            return configured
        return "pt" if self.settings.get("app.language") == "portuguese" else "en"

    def answer(
        self,
        question: Question,
        task: str = "explain",
        history: Optional[List[Dict[str, str]]] = None,
        user_message: Optional[str] = None,
        show_answer: bool = True,
        stream: bool = False,
    ) -> Any:
        language = self.answer_language()
        retrieval = self.retrieve(question)

        cache_query = self._cache_key(question, task, user_message, language)
        cached = self.cache.lookup(cache_query, language)
        if cached:
            answer_text, score, _ = cached
            return {
                "answer": answer_text,
                "task": task,
                "from_cache": True,
                "cache_score": round(score, 3),
                "citations": retrieval.citations,
                "graph_facts": retrieval.graph_facts,
                "retrieval": retrieval,
            }

        messages = build_messages(
            question=question,
            retrieval=retrieval,
            task=task,
            language=language,
            show_answer=show_answer,
            history=history,
        )
        if user_message:
            messages[-1]["content"] += f"\n\nPERGUNTA DO USUÁRIO: {user_message}"
            messages.append(
                {
                    "role": "system",
                    "content": (
                        "Responda exatamente à PERGUNTA DO USUÁRIO sobre a questão acima, "
                        "usando o contexto numerado."
                        if language == "pt"
                        else "Answer exactly the USER QUESTION about the question above, "
                             "using the numbered context."
                    ),
                }
            )

        if stream:
            return self._stream_answer(messages, retrieval, task, language, cache_query)

        try:
            text = self.client.chat(
                messages,
                temperature=float(self.model_conf.get("temperature", 0.2)),
                top_p=float(self.model_conf.get("top_p", 0.9)),
                num_ctx=int(self.model_conf.get("num_ctx", 8192)),
                max_tokens=int(self.model_conf.get("max_tokens", 700)),
                keep_alive=str(self.model_conf.get("keep_alive", "30m")),
            )
        except OllamaUnavailable as error:
            return {
                "answer": "",
                "error": str(error),
                "citations": retrieval.citations,
                "graph_facts": retrieval.graph_facts,
                "retrieval": retrieval,
            }

        if text.strip():
            self.cache.store(
                cache_query, text, language,
                model=self.model_conf.get("chat_model", ""),
            )
        return {
            "answer": text,
            "task": task,
            "from_cache": False,
            "citations": retrieval.citations,
            "graph_facts": retrieval.graph_facts,
            "retrieval": retrieval,
        }

    def _stream_answer(
        self,
        messages: List[Dict[str, str]],
        retrieval: RetrievalResult,
        task: str,
        language: str,
        cache_query: str,
    ):
        pieces: List[str] = []
        try:
            for piece in self.client.chat(
                messages,
                temperature=float(self.model_conf.get("temperature", 0.2)),
                top_p=float(self.model_conf.get("top_p", 0.9)),
                num_ctx=int(self.model_conf.get("num_ctx", 8192)),
                max_tokens=int(self.model_conf.get("max_tokens", 700)),
                keep_alive=str(self.model_conf.get("keep_alive", "30m")),
                stream=True,
            ):
                pieces.append(piece)
                yield {"type": "delta", "text": piece}
        except OllamaUnavailable as error:
            yield {"type": "error", "text": str(error)}
            return

        full = "".join(pieces)
        if full.strip():
            self.cache.store(
                cache_query, full, language,
                model=self.model_conf.get("chat_model", ""),
            )
        yield {
            "type": "done",
            "text": full,
            "citations": retrieval.citations,
            "graph_facts": retrieval.graph_facts,
            "from_cache": False,
        }

    @staticmethod
    def _cache_key(question: Question, task: str, user_message: Optional[str],
                   language: str) -> str:
        base = f"[{task}|{language}] {question.text_en}"
        if question.correct_answer:
            base += f" | gabarito {question.correct_answer}"
        if user_message:
            base += f" | pergunta: {user_message.strip().lower()}"
        return re.sub(r"\s+", " ", base)[:800]

    def precompute_questions(
        self,
        questions: Sequence[Question],
        progress: Optional[Callable[[int, int], None]] = None,
    ) -> int:
        computed = 0
        total = len(questions)
        for index, question in enumerate(questions, start=1):
            result = self.retrieve(question, use_cache=False)
            self.question_cache.set(
                question.id,
                {
                    "query": result.query[:600],
                    "chunks": [
                        {
                            "chunk_id": chunk.get("chunk_id"),
                            "doc_id": chunk.get("doc_id"),
                            "text": chunk.get("text", "")[:1600],
                            "page_start": chunk.get("page_start"),
                            "page_end": chunk.get("page_end"),
                            "score": chunk.get("score"),
                            "language": chunk.get("language"),
                            "section": chunk.get("section", ""),
                            "meta": chunk.get("meta", {}),
                        }
                        for chunk in result.chunks
                    ],
                    "citations": [
                        {
                            "ref": citation.ref,
                            "doc_id": citation.doc_id,
                            "title": citation.title,
                            "source_file": citation.source_file,
                            "page_start": citation.page_start,
                            "page_end": citation.page_end,
                            "language": citation.language,
                            "snippet": citation.snippet,
                            "score": citation.score,
                        }
                        for citation in result.citations
                    ],
                    "graph_facts": result.graph_facts,
                    "computed_at": time.strftime("%Y-%m-%dT%H:%M:%S"),
                },
            )
            computed += 1
            if progress and index % 25 == 0:
                progress(index, total)
        self.question_cache.save()
        if progress:
            progress(total, total)
        return computed
