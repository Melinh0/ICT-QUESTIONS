from __future__ import annotations

import json
import random
import re
from dataclasses import dataclass, field
from pathlib import Path
from typing import Any, Dict, Iterable, List, Optional, Sequence

from core.config import Settings
from core.models import Question
from core.translation import (
    TRANSLATION_SYSTEM_PROMPT,
    TranslationService,
    build_translation_user_message,
)

from .prompts import format_question, format_context, system_prompt
from .rag import RAGPipeline

TASK_VARIANTS = {
    "explain": {
        "pt": "Explique esta questão de certificação e os termos técnicos envolvidos.",
        "en": "Explain this certification question and the technical terms involved.",
    },
    "correct": {
        "pt": "Justifique por que a alternativa correta está correta.",
        "en": "Justify why the correct alternative is right.",
    },
    "wrong": {
        "pt": "Explique por que cada alternativa incorreta está errada.",
        "en": "Explain why each incorrect alternative is wrong.",
    },
}

@dataclass
class SFTExample:
    instruction: str
    input: str
    output: str
    source: str = "curated"
    meta: Dict[str, Any] = field(default_factory=dict)
    system: str = ""

    def to_messages(self, system: str) -> dict:
        user = "\n\n".join(
            part for part in (self.instruction, self.input) if part
        )
        return {
            "messages": [
                {"role": "system", "content": self.system or system},
                {"role": "user", "content": user},
                {"role": "assistant", "content": self.output},
            ],
            "source": self.source,
            "question_id": self.meta.get("question_id"),
        }

def _clean_explanation(text: str) -> str:
    text = re.sub(r"\s+\n", "\n", text or "").strip()
    text = re.sub(r"\n{3,}", "\n\n", text)
    return text

def curated_examples(
    questions: Sequence[Question], language: str = "pt"
) -> List[SFTExample]:
    examples: List[SFTExample] = []
    for question in questions:
        explanation = _clean_explanation(question.explanation)
        if len(explanation) < 40:
            continue
        instruction = (
            "Explique a questão abaixo e por que a alternativa correta está correta, "
            "de forma didática e citando os conceitos técnicos."
            if language == "pt"
            else "Explain the question below and why the correct alternative is right, "
                 "in a didactic way citing the technical concepts."
        )
        examples.append(
            SFTExample(
                instruction=instruction,
                input=format_question(question, show_answer=True),
                output=explanation,
                source="curated",
                meta={"question_id": question.id, "task": "explain"},
            )
        )
    return examples

def generated_examples(
    pipeline: RAGPipeline,
    questions: Sequence[Question],
    language: str = "pt",
    limit: int = 150,
    tasks: Sequence[str] = ("explain", "correct", "wrong"),
) -> List[SFTExample]:
    examples: List[SFTExample] = []
    selected = list(questions)[:limit]
    for question in selected:
        for task in tasks:
            retrieval = pipeline.retrieve(question)
            context = format_context(retrieval)
            instruction = TASK_VARIANTS.get(task, TASK_VARIANTS["explain"])[language]
            user = (
                f"{instruction}\n\n"
                f"{format_question(question, show_answer=True)}\n\n"
                f"CONTEXTO DOS DOCUMENTOS:\n{context or '(sem trechos relevantes)'}"
            )
            try:
                output = pipeline.client.chat(
                    messages=[
                        {"role": "system", "content": system_prompt(language)},
                        {"role": "user", "content": user},
                    ],
                    temperature=0.3,
                    max_tokens=420,
                    num_ctx=6144,
                )
            except Exception:
                continue
            output = _clean_explanation(output)
            if len(output) < 80:
                continue
            examples.append(
                SFTExample(
                    instruction=instruction,
                    input=format_question(question, show_answer=True),
                    output=output,
                    source="generated",
                    meta={
                        "question_id": question.id,
                        "task": task,
                        "citations": [c.ref for c in retrieval.citations],
                    },
                )
            )
    return examples

def write_dataset(
    examples: Sequence[SFTExample],
    output: Path,
    language: str = "pt",
    val_ratio: float = 0.05,
    seed: int = 42,
) -> Dict[str, Any]:
    output = Path(output)
    output.parent.mkdir(parents=True, exist_ok=True)
    items = list(examples)
    random.Random(seed).shuffle(items)

    val_size = max(1, int(len(items) * val_ratio)) if len(items) > 20 else 0
    train_items = items[: len(items) - val_size]
    val_items = items[len(items) - val_size:]

    system = system_prompt(language)
    train_path = output.with_suffix(".train.jsonl")
    val_path = output.with_suffix(".val.jsonl")

    for path, data in ((train_path, train_items), (val_path, val_items)):
        with open(path, "w", encoding="utf-8") as handle:
            for example in data:
                handle.write(
                    json.dumps(example.to_messages(system), ensure_ascii=False) + "\n"
                )

    stats = {
        "train": len(train_items),
        "val": len(val_items),
        "total": len(items),
        "sources": {
            source: sum(1 for e in items if e.source == source)
            for source in sorted({e.source for e in items})
        },
        "files": {
            "train": str(train_path),
            "val": str(val_path),
        },
    }
    (output.parent / "dataset_stats.json").write_text(
        json.dumps(stats, ensure_ascii=False, indent=2), encoding="utf-8"
    )
    return stats

def translation_examples(
    questions: Sequence[Question],
    service: TranslationService,
    target: str = "pt",
    limit: int = 0,
    cache_only: bool = False,
) -> List[SFTExample]:
    examples: List[SFTExample] = []
    selected = list(questions)[:limit] if limit else list(questions)
    for question in selected:
        try:
            if cache_only:
                payload = service.cached(question, target)
                if not payload:
                    continue
                context = service.prepare(question, target)
            else:
                payload = service.translate(question, target)
                context = service.prepare(question, target)
        except Exception:
            continue
        if not context.pieces or not payload:
            continue
        translated = {
            "statement": payload.get("statement", ""),
            "alternatives": payload.get("alternatives", {}),
            "explanation": payload.get("explanation", ""),
        }
        if target == "pt" and not translated["statement"]:
            continue
        if target == "en" and not translated["explanation"]:
            continue
        examples.append(
            SFTExample(
                instruction="",
                input=build_translation_user_message(context, target),
                output=json.dumps(translated, ensure_ascii=False, indent=1),
                source="translation",
                meta={"question_id": question.id, "task": "translate"},
                system=TRANSLATION_SYSTEM_PROMPT,
            )
        )
    return examples


def build_dataset(
    settings: Settings,
    questions: Sequence[Question],
    pipeline: Optional[RAGPipeline] = None,
    augment: bool = True,
    augment_limit: int = 120,
    language: str = "pt",
) -> Dict[str, Any]:
    output = settings.path("finetune.dataset")
    examples = curated_examples(questions, language=language)
    if augment:
        pipeline = pipeline or RAGPipeline(settings)
        examples.extend(
            generated_examples(
                pipeline, questions, language=language, limit=augment_limit
            )
        )
    return write_dataset(examples, output, language=language)

def training_config(settings: Settings) -> Dict[str, Any]:
    conf = settings.section("finetune")
    return {
        "base_model": conf.get("base_model"),
        "output_dir": conf.get("output_dir"),
        "max_seq_length": int(conf.get("max_seq_length", 2048)),
        "lora_r": int(conf.get("lora_r", 16)),
        "lora_alpha": int(conf.get("lora_alpha", 32)),
        "lora_dropout": float(conf.get("lora_dropout", 0.05)),
        "learning_rate": float(conf.get("learning_rate", 0.0002)),
        "epochs": int(conf.get("epochs", 2)),
        "batch_size": int(conf.get("batch_size", 2)),
        "gradient_accumulation_steps": int(
            conf.get("gradient_accumulation_steps", 8)
        ),
        "dataset": str(settings.path("finetune.dataset")),
    }
