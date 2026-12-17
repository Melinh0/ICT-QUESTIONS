#!/usr/bin/env python3
# -*- coding: utf-8 -*-

from __future__ import annotations

import argparse
import json
import sys
from pathlib import Path
from typing import Any, Dict

sys.path.insert(0, str(Path(__file__).resolve().parent.parent))

from ai.finetune import training_config  # noqa: E402
from ai.prompts import system_prompt  # noqa: E402
from core.config import Settings  # noqa: E402

MODELFILE_TEMPLATE = """# Modelo ICT-QUESTIONS com adaptador LoRA
# Uso:  ollama create ict-questions -f data/finetune/Modelfile
FROM {base_model}
ADAPTER {adapter_dir}
PARAMETER temperature 0.2
PARAMETER top_p 0.9
PARAMETER num_ctx 8192
SYSTEM \"\"\"{system}\"\"\"
"""

TARGET_MODULES = [
    "q_proj", "k_proj", "v_proj", "o_proj",
    "gate_proj", "up_proj", "down_proj",
]

def export_ollama(settings: Settings, output: Path) -> Path:
    config = training_config(settings)
    template = MODELFILE_TEMPLATE.format(
        base_model=config["base_model"],
        adapter_dir=str(Path(config["output_dir"])),
        system=system_prompt("pt"),
    )
    output.parent.mkdir(parents=True, exist_ok=True)
    output.write_text(template, encoding="utf-8")
    return output

def _load_dataset(config: Dict[str, Any]):
    from datasets import load_dataset

    return load_dataset(
        "json",
        data_files={
            "train": config["dataset"] + ".train.jsonl",
            "val": config["dataset"] + ".val.jsonl",
        },
    )

def _sft_config(config: Dict[str, Any]):
    try:
        from trl import SFTConfig
    except ImportError as error:
        raise SystemExit(
            "instale as dependências de treino: pip install trl datasets peft"
        ) from error

    return SFTConfig(
        output_dir=config["output_dir"],
        per_device_train_batch_size=config["batch_size"],
        gradient_accumulation_steps=config["gradient_accumulation_steps"],
        learning_rate=config["learning_rate"],
        num_train_epochs=config["epochs"],
        max_length=config["max_seq_length"],
        packing=False,
        logging_steps=10,
        save_strategy="epoch",
        fp16=True,
        report_to=[],
    )

def train(config: Dict[str, Any]) -> Path:
    output_dir = Path(config["output_dir"])
    output_dir.mkdir(parents=True, exist_ok=True)
    dataset = _load_dataset(config)
    use_unsloth = False
    try:
        import unsloth  # type: ignore  # noqa: F401

        use_unsloth = True
    except ImportError:
        print("Unsloth ausente — usando transformers + PEFT/TRL (mais lento)")

    if use_unsloth:
        from unsloth import FastLanguageModel  # type: ignore

        model, tokenizer = FastLanguageModel.from_pretrained(
            model_name=config["base_model"],
            max_seq_length=config["max_seq_length"],
            load_in_4bit=True,
        )
        model = FastLanguageModel.get_peft_model(
            model,
            r=config["lora_r"],
            lora_alpha=config["lora_alpha"],
            lora_dropout=config["lora_dropout"],
            bias="none",
            target_modules=TARGET_MODULES,
            use_gradient_checkpointing="unsloth",
        )
    else:
        from transformers import AutoModelForCausalLM, AutoTokenizer

        tokenizer = AutoTokenizer.from_pretrained(config["base_model"])
        model = AutoModelForCausalLM.from_pretrained(
            config["base_model"], torch_dtype="auto", device_map="auto"
        )

    def to_text(example):
        return tokenizer.apply_chat_template(example["messages"], tokenize=False)

    prepared = dataset.map(lambda example: {"text": to_text(example)})

    from trl import SFTTrainer

    trainer = SFTTrainer(
        model=model,
        tokenizer=tokenizer,
        train_dataset=prepared["train"],
        eval_dataset=prepared["val"],
        args=_sft_config(config),
    )
    trainer.train()
    trainer.save_model(str(output_dir))
    tokenizer.save_pretrained(str(output_dir))
    print(f"adaptador LoRA salvo em {output_dir}")
    return output_dir

def main(argv=None) -> int:
    parser = argparse.ArgumentParser(description="Treino LoRA (SFT) do modelo local - roda em maquina com GPU.")
    parser.add_argument("--dry-run", action="store_true",
                        help="só mostra a configuração e gera o Modelfile")
    args = parser.parse_args(argv)

    settings = Settings.load()
    config = training_config(settings)
    print(json.dumps(config, ensure_ascii=False, indent=2))

    modelfile = export_ollama(settings, settings.path("data.finetune") / "Modelfile")
    print(f"Modelfile gerado em {modelfile}")

    if args.dry_run:
        return 0
    if not Path(config["dataset"] + ".train.jsonl").exists():
        print("dataset ausente; rode: python -m pipeline.build_finetune_dataset")
        return 1

    train(config)
    return 0

if __name__ == "__main__":
    raise SystemExit(main())
