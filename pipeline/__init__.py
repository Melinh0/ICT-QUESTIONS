import sys

for _stream in (sys.stdout, sys.stderr):
    try:
        _stream.reconfigure(errors="replace")
    except (AttributeError, ValueError, OSError):
        pass

__all__ = [
    "build_finetune_dataset",
    "build_kgraph",
    "build_vectorstore",
    "extract_documents",
    "precompute_cache",
    "setup_models",
    "train_lora",
]
