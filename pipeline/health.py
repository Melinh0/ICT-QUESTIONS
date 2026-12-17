#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""Diagnóstico completo do ambiente, dos dados e dos índices.

    python -m pipeline.health [--json]

Verifica: dependências, Ollama e modelos, questões, documentos extraídos,
banco vetorial, grafo de conhecimento e caches.
"""

from __future__ import annotations

import argparse
import json
import sys
from pathlib import Path

sys.path.insert(0, str(Path(__file__).resolve().parent.parent))


def check(settings) -> dict:
    report: dict = {"ok": True, "checks": []}

    def record(name: str, ok: bool, detail: str) -> None:
        report["checks"].append({"name": name, "ok": ok, "detail": detail})
        if not ok:
            report["ok"] = False

    for module in ("customtkinter", "numpy", "yaml", "requests"):
        try:
            __import__(module)
            record(f"dependência {module}", True, "importável")
        except Exception as error:  # noqa: BLE001
            record(f"dependência {module}", False, str(error))

    store_path = settings.path("data.questions")
    try:
        count = len(json.loads(store_path.read_text(encoding="utf-8")))
        record("banco de questões", True, f"{store_path.name} ({count} registros)")
    except Exception as error:  # noqa: BLE001
        record("banco de questões", False, str(error))

    try:
        from ai.ollama_client import OllamaClient

        client = OllamaClient(
            base_url=settings.get("model.base_url"),
            chat_model=settings.get("model.chat_model"),
            embedding_model=settings.get("model.embedding_model"),
        )
        available = client.is_available()
        record("Ollama", available, "rodando em " + settings.get("model.base_url"))
        if available:
            models = client.list_models()
            for role, key in (
                ("chat", "model.chat_model"),
                ("embeddings", "model.embedding_model"),
            ):
                wanted = settings.get(key)
                have = client.has_model(wanted)
                record(
                    f"modelo de {role} ({wanted})",
                    have,
                    ", ".join(models) if models else "nenhum modelo instalado",
                )
    except Exception as error:  # noqa: BLE001
        record("Ollama", False, str(error))

    text_dir = settings.path("data.documents_text")
    documents = list(text_dir.glob("*.json")) if text_dir.exists() else []
    record(
        "documentos extraídos",
        bool(documents),
        f"{len(documents)} arquivos em {text_dir}",
    )

    try:
        from ai.rag import RAGPipeline

        pipeline = RAGPipeline(settings)
        health = pipeline.health()
        vector = health.get("vectorstore", {})
        record(
            "banco vetorial",
            bool(vector.get("chunks")),
            f"{vector.get('chunks', 0)} chunks / {vector.get('documents', 0)} documentos"
            f" / modelo {vector.get('model')}",
        )
        graph = health.get("graph", {})
        record(
            "grafo de conhecimento",
            bool(graph.get("nodes")),
            f"{graph.get('nodes', 0)} nós / {graph.get('edges', 0)} arestas",
        )
        cache = health.get("cache", {})
        record(
            "cache de respostas (CAG)",
            True,
            f"{cache.get('entries', 0)} entradas, {cache.get('reuse_hits', 0)} reusos",
        )
        record(
            "contexto pré-computado",
            health.get("precomputed_questions", 0) > 0,
            f"{health.get('precomputed_questions', 0)} questões",
        )
    except Exception as error:  # noqa: BLE001
        record("camada de IA", False, str(error))

    return report


def main(argv=None) -> int:
    parser = argparse.ArgumentParser(description="Diagnostico do ICT-QUESTIONS")
    parser.add_argument("--json", action="store_true", help="saída em JSON")
    args = parser.parse_args(argv)

    settings = __import__("core.config", fromlist=["Settings"]).Settings.load()
    report = check(settings)

    if args.json:
        print(json.dumps(report, ensure_ascii=False, indent=2))
    else:
        for item in report["checks"]:
            mark = "OK  " if item["ok"] else "FALHA"
            print(f"[{mark}] {item['name']}: {item['detail']}")
        print("\nstatus:", "pronto" if report["ok"] else "com pendências")
    return 0 if report["ok"] else 1


if __name__ == "__main__":
    raise SystemExit(main())