#!/usr/bin/env python3
# -*- coding: utf-8 -*-

from __future__ import annotations

import argparse
import json
import sys
from pathlib import Path

sys.path.insert(0, str(Path(__file__).resolve().parent.parent))

from ai.finetune import translation_examples, write_dataset  # noqa: E402
from core.config import Settings  # noqa: E402
from core.store import QuestionStore  # noqa: E402

from pipeline.precompute_translations import _build_stack  # noqa: E402


def main(argv=None) -> int:
    parser = argparse.ArgumentParser(
        description=(
            "Gera dataset SFT de tradução (enunciado + alternativas) "
            "para o fine-tuning LoRA do modelo local."
        )
    )
    parser.add_argument("--limit", type=int, default=200, help="quantidade de questões")
    parser.add_argument(
        "--target", choices=("pt", "en"), default="pt", help="idioma de destino"
    )
    parser.add_argument(
        "--skip-translate",
        action="store_true",
        help="usa apenas traduções já em cache (não chama o LLM)",
    )
    args = parser.parse_args(argv)

    settings = Settings.load()
    store = QuestionStore(settings)
    try:
        questions = store.load()
    except (FileNotFoundError, ValueError) as error:
        print(error)
        return 1

    service = _build_stack(settings)
    selected = questions[: args.limit]

    if not args.skip_translate:
        print(f"traduzindo {len(selected)} questões (cache-first)…")
        for index, question in enumerate(selected, start=1):
            try:
                service.translate(question, args.target)
            except Exception as error:
                print(f"\n[traducao] falha na questão {question.id}: {error}")
            if index % 10 == 0 or index == len(selected):
                print(f"\r  {index}/{len(selected)}", end="", flush=True)
        print()

    examples = translation_examples(
        selected,
        service,
        target=args.target,
        limit=args.limit,
        cache_only=args.skip_translate,
    )
    if not examples:
        print("nenhum exemplo gerado; verifique o modelo local ou o cache de traduções")
        return 1

    output = settings.path("finetune.translation_dataset")
    stats = write_dataset(examples, output, language="pt")
    print(json.dumps(stats, ensure_ascii=False, indent=2))
    return 0


if __name__ == "__main__":
    raise SystemExit(main())
