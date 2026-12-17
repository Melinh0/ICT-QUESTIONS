#!/usr/bin/env python3
# -*- coding: utf-8 -*-

from __future__ import annotations

import argparse
import json
import sys
import time
from pathlib import Path
from typing import Dict, List

sys.path.insert(0, str(Path(__file__).resolve().parent.parent))

from ai.chunking import Document, chunk_document  # noqa: E402
from ai.kag import KnowledgeGraph  # noqa: E402
from ai.vectorstore import VectorStore  # noqa: E402
from core.config import Settings  # noqa: E402

def main(argv=None) -> int:
    parser = argparse.ArgumentParser(description="Constroi o grafo de conhecimento (KAG) a partir dos documentos extraidos.")
    parser.add_argument("--no-llm", action="store_true",
                        help="usa apenas extração por padrões (mais rápida)")
    parser.add_argument("--llm-chunks", type=int, default=400,
                        help="quantidade de chunks enviados ao modelo local")
    args = parser.parse_args(argv)

    settings = Settings.load()
    text_dir = settings.path("data.documents_text")
    graph_path = settings.path("data.knowledge")
    graph = KnowledgeGraph(path=graph_path)
    graph.nodes, graph.edges, graph.meta = {}, [], {}
    graph._index = {}
    graph._reindex()

    documents: List[Document] = []
    for path in sorted(text_dir.glob("*.json")):
        if path.name == "index.json":
            continue
        try:
            documents.append(Document.from_dict(json.loads(path.read_text(encoding="utf-8"))))
        except (OSError, ValueError):
            continue
    if not documents:
        print(f"nenhum documento em {text_dir}")
        print("rode antes: python -m pipeline.extract_documents")
        return 1

    use_llm = not args.no_llm and bool(settings.get("kag.llm_extraction", True))
    if use_llm:
        client = None
        try:
            from ai.ollama_client import OllamaClient

            client = OllamaClient(
                base_url=settings.get("model.base_url"),
                chat_model=settings.get("model.chat_model"),
            )
            if not client.is_available():
                print("  ! Ollama indisponível: usando apenas extração por padrões")
                client = None
        except Exception:
            client = None
        graph.client = client
    else:
        print("extração apenas por padrões (--no-llm)")

    started = time.time()
    per_document = max(1, args.llm_chunks // max(1, len(documents)))
    llm_chunk_ids: set = set()
    for document in documents:
        doc_chunks = chunk_document(document)
        if not doc_chunks:
            continue
        step = max(1, len(doc_chunks) // per_document)
        picked = 0
        for position in range(0, len(doc_chunks), step):
            llm_chunk_ids.add(doc_chunks[position].chunk_id)
            picked += 1
            if picked >= per_document:
                break

    for index, document in enumerate(documents, start=1):
        chunks = chunk_document(document)
        added = graph.ingest_chunks(
            chunks,
            {document.doc_id: document},
            use_llm=use_llm,
            max_llm_chunks=args.llm_chunks,
            llm_chunk_ids=llm_chunk_ids or None,
        )
        print(f"  [{index}/{len(documents)}] {document.title[:48]:50s} "
              f"+{added} relações → {len(graph.nodes)} nós / {len(graph.edges)} arestas")

    graph.save()
    stats = graph.stats()
    print(json.dumps(stats, ensure_ascii=False, indent=2))
    print(f"pronto em {time.time() - started:.1f}s → {graph_path}")
    return 0

if __name__ == "__main__":
    raise SystemExit(main())
