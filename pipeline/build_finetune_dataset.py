#!/usr/bin/env python3
# -*- coding: utf-8 -*-

from __future__ import annotations

import argparse
import json
import sys
from pathlib import Path

sys.path.insert(0, str(Path(__file__).resolve().parent.parent))

from ai.finetune import build_dataset  # noqa: E402
from core.config import Settings  # noqa: E402
from core.store import QuestionStore  # noqa: E402

def main(argv=None) -> int:
    parser = argparse.ArgumentParser(description="Gera o dataset de fine-tuning (SFT) para o modelo local.")
    parser.add_argument("--augment-limit", type=int, default=120,
                        help="quantas questões geram exemplos extras com o LLM local")
    parser.add_argument("--no-augment", action="store_true",
                        help="usa apenas as explicações já curadas")
    args = parser.parse_args(argv)

    settings = Settings.load()
    store = QuestionStore(settings)
    try:
        questions = store.load()
    except (FileNotFoundError, ValueError) as error:
        print(error)
        return 1

    language = "pt" if settings.get("app.language") == "portuguese" else "pt"
    stats = build_dataset(
        settings,
        questions,
        augment=not args.no_augment,
        augment_limit=args.augment_limit,
        language=language,
    )
    print(json.dumps(stats, ensure_ascii=False, indent=2))
    return 0

if __name__ == "__main__":
    raise SystemExit(main())
