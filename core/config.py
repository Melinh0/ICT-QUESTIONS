from __future__ import annotations

import copy
import os
from pathlib import Path
from typing import Any, Dict, Optional

try:
    import yaml  # type: ignore
except Exception:
    yaml = None  # type: ignore

BASE_DIR = Path(__file__).resolve().parent.parent
CONFIG_PATH = BASE_DIR / "config" / "settings.yaml"
LOCAL_CONFIG_PATH = BASE_DIR / "config" / "settings.local.yaml"

DEFAULTS: Dict[str, Any] = {
    "app": {
        "name": "ICT-QUESTIONS",
        "window": "1180x860",
        "min_window": "940x680",
        "font": "Segoe UI",
        "language": "english",
        "theme": "dark",
    },
    "data": {
        "questions": "questoes_explicadas/explicacoes_completas.json",
        "backup": "backup/study_backup.json",
        "documents_raw": "data/documents/raw",
        "documents_text": "data/documents/text",
        "vectorstore": "data/vectorstore",
        "knowledge": "data/knowledge/graph.json",
        "cache": "data/cache",
        "finetune": "data/finetune",
    },
    "model": {
        "provider": "ollama",
        "base_url": "http://127.0.0.1:11434",
        "chat_model": "qwen2.5:3b-instruct",
        "embedding_provider": "sentence",
        "embedding_model": "nomic-embed-text",
        "embedding_model_sentence": "paraphrase-multilingual-MiniLM-L12-v2",
        "embedding_batch": 32,
        "temperature": 0.2,
        "top_p": 0.9,
        "num_ctx": 8192,
        "max_tokens": 700,
        "keep_alive": "30m",
        "timeout": 180,
        "enabled": True,
        "response_language": "auto",
    },
    "rag": {
        "enabled": True,
        "top_k": 6,
        "chunk_chars": 1200,
        "chunk_overlap": 160,
        "hybrid": True,
        "max_context_chars": 6000,
        "min_score": 0.18,
        "show_citations": True,
    },
    "cag": {
        "enabled": True,
        "db": "data/cache/cag.sqlite",
        "similarity": 0.93,
        "max_entries": 4000,
        "ttl_days": 90,
        "precompute_questions": True,
        "prefix_freeze": True,
    },
    "kag": {
        "enabled": True,
        "graph": "data/knowledge/graph.json",
        "max_hops": 2,
        "max_facts": 12,
        "llm_extraction": True,
        "llm_chunks": 400,
        "fuzzy_threshold": 0.82,
    },
    "finetune": {
        "dataset": "data/finetune/sft_dataset.jsonl",
        "translation_dataset": "data/finetune/translation_dataset.jsonl",
        "base_model": "qwen2.5:3b-instruct",
        "output_dir": "data/finetune/models/ict-questions-lora",
        "lora_r": 16,
        "lora_alpha": 32,
        "lora_dropout": 0.05,
        "epochs": 2,
        "learning_rate": 0.0002,
        "batch_size": 2,
        "gradient_accumulation_steps": 8,
        "max_seq_length": 2048,
    },
    "translation": {
        "provider": "google",
        "use_local_llm": True,
        "smart_terms": True,
        "auto": True,
        "precompute_limit": 100,
        "cache": "data/cache/translations.json",
    },
}

def _deep_merge(base: dict, override: dict) -> dict:
    out = copy.deepcopy(base)
    for key, value in (override or {}).items():
        if isinstance(value, dict) and isinstance(out.get(key), dict):
            out[key] = _deep_merge(out[key], value)
        else:
            out[key] = value
    return out

def _coerce(value: Any, reference: Any) -> Any:
    if isinstance(reference, bool):
        return str(value).strip().lower() in ("1", "true", "yes", "on")
    if isinstance(reference, int) and not isinstance(reference, bool):
        try:
            return int(value)
        except (TypeError, ValueError):
            return reference
    if isinstance(reference, float):
        try:
            return float(value)
        except (TypeError, ValueError):
            return reference
    return value

def _apply_env(data: dict) -> dict:
    out = copy.deepcopy(data)
    for section, values in list(out.items()):
        if not isinstance(values, dict):
            continue
        for key, value in list(values.items()):
            env_key = f"ICT_{section.upper()}__{key.upper()}"
            if env_key in os.environ:
                out[section][key] = _coerce(os.environ[env_key], value)
    return out

class Settings:
    def __init__(self, data: Optional[Dict[str, Any]] = None):
        self._data = data or copy.deepcopy(DEFAULTS)
        self._path_overrides: Dict[str, Path] = {}

    def section(self, name: str) -> Dict[str, Any]:
        return self._data.get(name, {})

    def get(self, dotted: str, default: Any = None) -> Any:
        node: Any = self._data
        for part in dotted.split("."):
            if not isinstance(node, dict) or part not in node:
                return default
            node = node[part]
        return node

    def set(self, dotted: str, value: Any) -> None:
        parts = dotted.split(".")
        node = self._data
        for part in parts[:-1]:
            node = node.setdefault(part, {})
            if not isinstance(node, dict):
                raise KeyError(dotted)
        node[parts[-1]] = value

    def as_dict(self) -> Dict[str, Any]:
        return copy.deepcopy(self._data)

    def path(self, dotted: str) -> Path:
        raw = self.get(dotted)
        if raw is None:
            raise KeyError(f"configuração ausente: {dotted}")
        candidate = Path(str(raw))
        if candidate.is_absolute():
            return candidate
        return (BASE_DIR / candidate).resolve()

    def set_path(self, dotted: str, path: Path) -> None:
        self._path_overrides[dotted] = path

    @classmethod
    def load(cls, config_path: Optional[Path] = None) -> "Settings":
        data = copy.deepcopy(DEFAULTS)
        path = config_path or CONFIG_PATH
        if path.exists() and yaml is not None:
            loaded = yaml.safe_load(path.read_text(encoding="utf-8")) or {}
            data = _deep_merge(data, loaded)
        elif path.exists() and yaml is None:
            print(f"[config] PyYAML ausente; usando defaults ({path} ignorado)")
        if LOCAL_CONFIG_PATH.exists() and yaml is not None:
            local = yaml.safe_load(LOCAL_CONFIG_PATH.read_text(encoding="utf-8")) or {}
            data = _deep_merge(data, local)
        return cls(_apply_env(data))

    def with_overrides(self, **overrides: Any) -> "Settings":
        clone = Settings(self.as_dict())
        for key, value in overrides.items():
            if "__" in key:
                section, option = key.split("__", 1)
                clone._data.setdefault(section, {})[option] = value
            else:
                clone._data[key] = value
        return clone

    def save_local(self, path: Optional[Path] = None) -> Path:
        target = path or LOCAL_CONFIG_PATH
        if yaml is None:
            return target
        target.parent.mkdir(parents=True, exist_ok=True)
        target.write_text(
            yaml.safe_dump(self._data, allow_unicode=True, sort_keys=False),
            encoding="utf-8",
        )
        return target

def load_settings(config_path: Optional[Path] = None) -> Settings:
    return Settings.load(config_path)
