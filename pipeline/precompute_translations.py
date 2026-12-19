#!/usr/bin/env python3
# -*- coding: utf-8 -*-

from __future__ import annotations

import argparse
import sys
import time
from pathlib import Path

sys.path.insert(0, str(Path(__file__).resolve().parent.parent))

from core.config import Settings  # noqa: E402
from core.store import QuestionStore  # noqa: E402
from core.translation import TranslationService  # noqa: E402


def _build_stack(settings: Settings):
    pipeline = None
    client = None
    try:
        from ai.rag import RAGPipeline

        pipeline = RAGPipeline(settings)
        client = pipeline.client
        print("[rag] contexto RAG/KAG ativo para a tradução")
    except Exception as error:
        print(f"[rag] contexto RAG/KAG indisponível: {error}")
        try:
            from ai.ollama_client import OllamaClient

            client = OllamaClient(
                base_url=str(settings.get("model.base_url", "http://127.0.0.1:11434")),
                chat_model=str(settings.get("model.chat_model", "qwen2.5:3b-instruct")),
            )
        except Exception as inner:
            print(f"[ai] cliente LLM local indisponível: {inner}")
    return TranslationService(settings, client=client, retriever=pipeline)


def main(argv=None) -> int:
    parser = argparse.ArgumentParser(
        description="Pré-computa traduções das questões no cache (CAG antecipatório)."
    )
    parser.add_argument("--limit", type=int, default=0, help="limita a quantidade de questões")
    parser.add_argument(
        "--target", choices=("pt", "en"), default="pt", help="idioma de destino"
    )
    parser.add_argument("--force", action="store_true", help="ignora o cache existente")
    args = parser.parse_args(argv)

    settings = Settings.load()
    store = QuestionStore(settings)
    try:
        questions = store.load()
    except (FileNotFoundError, ValueError) as error:
        print(error)
        return 1

    service = _build_stack(settings)
    selected = questions[: args.limit] if args.limit else questions
    print(f"pré-computando traduções ({args.target}) de {len(selected)} questões…")
    started = time.time()
    done = 0
    failed = 0
    for index, question in enumerate(selected, start=1):
        try:
            service.translate(question, args.target, force=args.force)
            done += 1
        except Exception as error:
            failed += 1
            print(f"\n[traducao] falha na questão {question.id}: {error}")
        if index % 10 == 0 or index == len(selected):
            print(f"\r  {index}/{len(selected)} questões", end="", flush=True)
    print(
        f"\npronto em {time.time() - started:.1f}s → "
        f"{service.cache_path} ({done} traduzidas, {failed} falhas)"
    )
    return 0


if __name__ == "__main__":
    raise SystemExit(main())
