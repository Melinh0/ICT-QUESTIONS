#!/usr/bin/env python3
# -*- coding: utf-8 -*-

from __future__ import annotations

import argparse
import sys
import time
from pathlib import Path

sys.path.insert(0, str(Path(__file__).resolve().parent.parent))

from ai.rag import RAGPipeline  # noqa: E402
from core.config import Settings  # noqa: E402
from core.store import QuestionStore  # noqa: E402

def main(argv=None) -> int:
    parser = argparse.ArgumentParser(description="Pre-computa o contexto RAG/KAG de todas as questoes (CAG antecipatorio).")
    parser.add_argument("--limit", type=int, default=0, help="limita a quantidade de questões")
    args = parser.parse_args(argv)

    settings = Settings.load()
    store = QuestionStore(settings)
    try:
        questions = store.load()
    except (FileNotFoundError, ValueError) as error:
        print(error)
        return 1

    pipeline = RAGPipeline(settings)
    if not pipeline.is_ready():
        print("banco vetorial não encontrado")
        print("rode antes: python -m pipeline.build_vectorstore")
        return 1

    selected = questions[: args.limit] if args.limit else questions
    print(f"pré-computando contexto de {len(selected)} questões…")
    started = time.time()
    pipeline.precompute_questions(
        selected,
        progress=lambda done, total: print(
            f"\r  {done}/{total} questões", end="", flush=True
        ),
    )
    print(f"\npronto em {time.time() - started:.1f}s → "
          f"{pipeline.question_cache.path} ({len(pipeline.question_cache)} questões)")
    return 0

if __name__ == "__main__":
    raise SystemExit(main())
