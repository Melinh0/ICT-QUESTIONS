#!/usr/bin/env python3
# -*- coding: utf-8 -*-

from __future__ import annotations

import json
import sys
import tempfile
from pathlib import Path

sys.path.insert(0, str(Path(__file__).resolve().parent.parent))

from ai.chunking import Document, chunk_document
from ai.cag import PrefixFreezer, QuestionContextCache, ResponseCache
from ai.kag import KnowledgeGraph, entity_id
from ai.prompts import build_messages, format_context, format_question
from ai.vectorstore import VectorStore
from core.config import Settings
from core.models import Question
from core.store import QuestionStore
from core.textutil import detect_language, normalize, slugify, snippet

def _question(qid: int = 1) -> Question:
    return Question(
        id=qid,
        text_en="Which package provides the SSH server on openEuler?",
        alternatives={},
        correct_answer="B",
        explanation="O pacote openssh-server hospeda o serviço.",
        level="HCIA",
        track="Computing",
        has_answer=True,
    )

def _doc(doc_id: str = "doc-a") -> Document:
    return Document(
        doc_id=doc_id,
        title="System Management",
        source_file="doc.pdf",
        kind="pdf",
        language="en",
        tags=["openeuler"],
        pages=[
            "System Management\n\nTask Management\n\nsystemctl start sshd enables the sshd service.",
            "Network Management\n\nnmcli con show lists connections.",
        ],
    )

def test_config_defaults_and_overrides():
    settings = Settings.load()
    assert settings.get("model.chat_model") == "qwen2.5:3b-instruct"
    assert settings.get("rag.top_k") == 6
    custom = settings.with_overrides(rag__top_k=3)
    assert custom.get("rag.top_k") == 3
    assert settings.get("rag.top_k") == 6
    assert settings.path("data.questions").name == "explicacoes_completas.json"

def test_question_store_roundtrip():
    settings = Settings.load()
    store = QuestionStore(settings)
    store.questions = [_question()]
    store.original = [_question()]
    with tempfile.TemporaryDirectory() as tmp:
        store.backup_path = Path(tmp) / "bkp.json"
        answers = {0: "B"}
        performance = {"correct": 1, "incorrect": 0}
        assert store.save_backup(answers, performance, "dark", language="portuguese")
        theme, loaded, perf, language = store.load_backup()
        assert theme == "dark" and language == "portuguese"
        assert loaded == answers and perf == performance
        payload = json.loads(store.backup_path.read_text(encoding="utf-8"))
        store.apply_backup(payload)
        assert store.questions[0].correct_answer == "B"

def test_recompute_performance():
    store = QuestionStore(Settings.load())
    store.questions = [_question(1), _question(2)]
    performance, correctness = store.recompute_performance({0: "B", 1: "A"})
    assert performance == {"correct": 1, "incorrect": 1}
    assert correctness[0] is True and correctness[1] is False

def test_chunking_keeps_pages_and_sections():
    document = _doc()
    chunks = chunk_document(document, chunk_chars=80, overlap=10)
    assert chunks, "esperado ao menos um chunk"
    for chunk in chunks:
        assert chunk.doc_id == "doc-a"
        assert chunk.page_start >= 1
        assert chunk.language == "en"
    assert all(chunk.text.strip() for chunk in chunks)

def test_document_serialization():
    document = _doc()
    restored = Document.from_dict(document.to_dict())
    assert restored.doc_id == document.doc_id
    assert restored.pages == document.pages
    assert restored.tags == document.tags

class _FakeEmbedder:
    def embed_one(self, text: str):
        return [1.0, 0.0, 0.0] if "ssh" in text else [0.0, 1.0, 0.0]

def test_vectorstore_search_without_ollama():
    import numpy as np

    with tempfile.TemporaryDirectory() as tmp:
        store = VectorStore(
            directory=Path(tmp) / "vs",
            embedder=_FakeEmbedder(),
            embedding_model="fake",
        )
        store.matrix = np.array([[1.0, 0.0, 0.0], [0.0, 1.0, 0.0]], dtype=np.float32)
        store.chunks = [
            {
                "chunk_id": "a#1", "doc_id": "a", "text": "systemctl start sshd",
                "page_start": 1, "page_end": 1, "language": "en",
                "meta": {"title": "A", "tags": ["openeuler"]},
            },
            {
                "chunk_id": "b#1", "doc_id": "b", "text": "def example(): pass",
                "page_start": 2, "page_end": 2, "language": "pt",
                "meta": {"title": "B", "tags": ["python"]},
            },
        ]
        store.meta = {"model": "fake", "dim": 3, "count": 2}

        results = store.search("ssh service", top_k=1, hybrid=False)
        assert results and results[0]["doc_id"] == "a"
        assert results[0]["page_start"] == 1

        filtered = store.search("ssh", top_k=5, hybrid=False, language="pt")
        assert [item["doc_id"] for item in filtered] == ["b"]

        store.save()
        reloaded = VectorStore(directory=Path(tmp) / "vs", embedder=_FakeEmbedder())
        assert reloaded.load()
        assert reloaded.stats()["chunks"] == 2

def test_graph_rules_and_facts():
    graph = KnowledgeGraph()
    document = _doc()
    added = graph.ingest_chunks(chunk_document(document), {document.doc_id: document})
    assert added > 0
    assert graph.nodes, "grafo deve conter entidades"
    unit = entity_id("sshd")
    assert unit in graph.nodes
    facts = graph.facts_for(
        "How to start sshd on openEuler?", language="en"
    )
    assert facts, "esperado ao menos um fato do grafo"
    assert any("sshd" in fact for fact in facts)

def test_cache_prefix_freeze_and_question_cache():
    freezer = PrefixFreezer(enabled=True)
    first = freezer.system_message("regras fixas")
    second = freezer.system_message("regras fixas")
    assert first == second
    assert freezer.version == 1
    changed = freezer.system_message("outras regras")
    assert changed != first
    assert freezer.version == 2

    with tempfile.TemporaryDirectory() as tmp:
        cache = QuestionContextCache(Path(tmp) / "q.json")
        cache.set(7, {"chunks": []})
        cache.save()
        reloaded = QuestionContextCache(Path(tmp) / "q.json")
        assert reloaded.get(7) == {"chunks": []}
        assert reloaded.get(8) is None

def test_prompts_build_messages():
    from core.models import RetrievalResult

    question = _question()
    question.alternatives = {}
    retrieval = RetrievalResult(query="ssh")
    retrieval.citations = [
        __import__("core.models", fromlist=["Citation"]).Citation(
            ref=1, doc_id="d", title="Doc", source_file="d.pdf",
            page_start=3, page_end=3, language="en", snippet="...", score=0.9
        )
    ]
    retrieval.chunks = [
        {
            "chunk_id": "d#1", "text": "openssh-server fornece o serviço sshd.",
            "page_start": 3, "page_end": 3,
        }
    ]
    retrieval.graph_facts = ["systemctl gerencia sshd"]
    messages = build_messages(question, retrieval, task="explain", language="pt")
    assert messages[0]["role"] == "system"
    assert messages[-1]["role"] == "user"
    assert "[1]" in messages[-1]["content"]
    assert "GABARITO" in messages[-1]["content"]
    free = build_messages(question, retrieval, task="free", language="pt")
    assert "EXPLANATION" not in free[-1]["content"].split("CONTEXTO")[0]

def test_textutil_helpers():
    assert normalize("café") == "café"
    assert detect_language("você pode instalar o pacote no servidor") == "pt"
    assert detect_language("you can install the package on the server") == "en"
    assert slugify("System Management") == "system-management"
    assert snippet("a" * 500).endswith("…")

def test_response_cache_requires_model():
    with tempfile.TemporaryDirectory() as tmp:
        cache = ResponseCache(
            Path(tmp) / "c.sqlite", client=None, enabled=False
        )
        try:
            assert cache.lookup("ola") is None
            assert cache.stats()["entries"] == 0
        finally:
            cache.close()

def test_has_model_requires_exact_tag():
    from ai.ollama_client import OllamaClient

    client = OllamaClient()
    client.list_models = lambda: [
        "qwen2.5:0.5b",
        "nomic-embed-text:latest",
        "llama3.1:8b",
    ]
    assert client.has_model("qwen2.5:0.5b")
    assert client.has_model("qwen2.5:0.5b:latest")
    assert client.has_model("nomic-embed-text")
    assert client.has_model("nomic-embed-text:latest")
    assert client.has_model("llama3.1:8b")
    assert not client.has_model("qwen2.5:3b-instruct")
    assert not client.has_model("qwen2.5")

if __name__ == "__main__":
    failures = 0
    for name, function in sorted(globals().items()):
        if name.startswith("test_") and callable(function):
            try:
                function()
                print(f"  ok  {name}")
            except Exception as error:  # noqa: BLE001
                failures += 1
                print(f"  FAIL {name}: {error}")
    print("falhas:", failures)
    sys.exit(1 if failures else 0)
