#!/usr/bin/env python3
# -*- coding: utf-8 -*-

from __future__ import annotations

import argparse
import json
import sys
import time
from pathlib import Path
from typing import List

sys.path.insert(0, str(Path(__file__).resolve().parent.parent))

from ai.chunking import Document  # noqa: E402
from ai.vectorstore import VectorStore  # noqa: E402
from core.config import Settings  # noqa: E402

def load_documents(text_dir: Path) -> List[Document]:
    documents: List[Document] = []
    for path in sorted(text_dir.glob("*.json")):
        if path.name in ("index.json",):
            continue
        try:
            documents.append(Document.from_dict(json.loads(path.read_text(encoding="utf-8"))))
        except (OSError, ValueError) as error:
            print(f"  ! {path.name}: {error}")
    return documents

def main(argv=None) -> int:
    parser = argparse.ArgumentParser(description="Constroi o banco vetorial (RAG) a partir de data/documents/text.")
    parser.add_argument("--force", action="store_true", help="reconstrói mesmo se existir")
    args = parser.parse_args(argv)

    settings = Settings.load()
    text_dir = settings.path("data.documents_text")
    from ai.embeddings import create_embedder

    store = VectorStore(
        directory=settings.path("data.vectorstore"),
        embedder=create_embedder(settings),
        embedding_model=settings.get("model.embedding_model", "nomic-embed-text"),
    )

    if store.is_ready() and not args.force:
        print(f"índice já existe em {store.directory}")
        print(json.dumps(store.stats(), ensure_ascii=False, indent=2))
        print("use --force para reconstruir")
        return 0

    documents = load_documents(text_dir)
    if not documents:
        print(f"nenhum documento em {text_dir}")
        print("rode antes: python -m pipeline.extract_documents")
        return 1

    print(f"{len(documents)} documentos · gerando embeddings com "
          f"{settings.get('model.embedding_provider')}: {getattr(store.embedder, 'name', '?')} "
          f"({getattr(store.embedder, 'dimension', '?')} dims)…")
    started = time.time()
    meta = store.build(
        documents,
        chunk_chars=int(settings.get("rag.chunk_chars", 1200)),
        overlap=int(settings.get("rag.chunk_overlap", 160)),
        progress=lambda done, total, label: print(
            f"\r  {label}: {done}/{total}", end="", flush=True
        ),
    )
    print()
    print(json.dumps(meta, ensure_ascii=False, indent=2)[:600])
    print(f"pronto em {time.time() - started:.1f}s → {store.directory}")
    return 0

if __name__ == "__main__":
    raise SystemExit(main())
