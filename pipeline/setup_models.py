#!/usr/bin/env python3
# -*- coding: utf-8 -*-

from __future__ import annotations

import argparse
import subprocess
import sys
from pathlib import Path

sys.path.insert(0, str(Path(__file__).resolve().parent.parent))

from ai.ollama_client import OllamaClient  # noqa: E402
from core.config import Settings  # noqa: E402

REQUIRED = (("chat", "qwen2.5:3b-instruct"), ("embedding", "nomic-embed-text"))

def main(argv=None) -> int:
    parser = argparse.ArgumentParser(description="Garante que os modelos locais necessarios existem no Ollama.")
    parser.add_argument("--pull", action="store_true", help="baixa modelos ausentes")
    args = parser.parse_args(argv)

    settings = Settings.load()
    client = OllamaClient(
        base_url=settings.get("model.base_url"),
        chat_model=settings.get("model.chat_model"),
        embedding_model=settings.get("model.embedding_model"),
    )

    if not client.is_available():
        print("Ollama não está rodando. Inicie com:  ollama serve")
        return 1

    installed = client.list_models()
    print(f"Ollama OK · modelos instalados: {', '.join(installed) or '(nenhum)'}")

    configured = [
        client.chat_model,
        client.embedding_model,
    ]
    missing = [
        model for model in configured
        if model.split(":")[0] not in {m.split(":")[0] for m in installed}
    ]
    if not missing:
        print("todos os modelos configurados estão disponíveis")
        return 0

    print(f"faltando: {', '.join(missing)}")
    if not args.pull:
        print("rode com --pull para baixar (ou: ollama pull <modelo>)")
        return 2

    for model in missing:
        print(f"baixando {model}…")
        result = subprocess.run(["ollama", "pull", model])
        if result.returncode != 0:
            print(f"falha ao baixar {model}")
            return result.returncode
    print("pronto")
    return 0

if __name__ == "__main__":
    raise SystemExit(main())
