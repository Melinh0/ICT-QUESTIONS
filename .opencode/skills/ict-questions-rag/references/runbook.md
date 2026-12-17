# Runbook

## Preparo do ambiente

```bash
python3 -m venv .venv
.venv/bin/pip install -r requirements.txt
.venv/bin/python -m pipeline.setup_models --pull   # baixa modelos no Ollama
ollama serve                                        # se ainda não estiver rodando
```

## Pipeline completo (ordem importa)

```bash
.venv/bin/python -m pipeline.extract_documents      # ZIP -> texto normalizado
.venv/bin/python -m pipeline.build_vectorstore      # embeddings + índice
.venv/bin/python -m pipeline.build_kgraph --no-llm  # rápido, só padrões
.venv/bin/python -m pipeline.build_kgraph           # completo, com LLM (lento em CPU)
.venv/bin/python -m pipeline.precompute_cache       # contexto de todas as questões
.venv/bin/python -m pipeline.build_finetune_dataset
```

## Regeneração seletiva

| situação | comando |
| --- | --- |
| novos PDFs/DOCX em `data/documents/raw` | `extract_documents` → `build_vectorstore` → `build_kgraph` → `precompute_cache` |
| mudou `rag.chunk_chars`/`overlap` | `build_vectorstore --force` → `precompute_cache` |
| mudou `model.embedding_model` | `build_vectorstore --force` |
| mudou o banco de questões | `precompute_cache` |
| respostas parecendo defasadas | apagar `data/cache/cag.sqlite` e `questions_cache.json` |
| grafo inconsistente | `build_kgraph` (recria do zero) |

## Sintomas e correções

| sintoma | causa | correção |
| --- | --- | --- |
| UI mostra “Modelo local indisponível” | Ollama parado ou modelo ausente | `ollama serve`; `pipeline.setup_models --pull` |
| `Tutor IA` sem conteúdo | índice ausente | `build_vectorstore` |
| citações estranhas/duplicadas | chunking com ruído de PDF | ajustar `rag.chunk_chars`, revisar `data/documents/text` |
| respostas repetidas idênticas | cache semântico agressivo | subir `cag.similarity` ou limpar `data/cache/cag.sqlite` |
| grafo com nós gigantes | extração LLM capturando lixo | `build_kgraph --no-llm` ou reduzir `kag.llm_chunks` |
| lentidão extrema em CPU | `num_ctx`/`max_tokens` altos | baixar `model.num_ctx` (4096) e `max_tokens` (400) |
| backup não carrega | JSON corrompido | renomear `backup/study_backup.json`; o app recria |

## Parâmetros de afinação (config/settings.yaml)

- `rag.top_k`: mais chunks = mais contexto e mais tokens; 6 é o equilíbrio em CPU.
- `rag.min_score`: 0.18 descarta chunks sem relação com a pergunta.
- `cag.similarity`: 0.93 é conservador; 0.88 reutiliza mais (risco de resposta errada).
- `kag.max_hops`: 2 é suficiente para comandos→serviços→arquivos.
- `model.temperature`: 0.2 mantém explicações fiéis ao contexto.
- `model.num_ctx`: modelo 3B em CPU — 8192 já é pesado; 4096 acelera.

## Verificação rápida de saúde

```bash
.venv/bin/python - <<'PY'
from ai.rag import RAGPipeline
p = RAGPipeline()
import json; print(json.dumps(p.health(), ensure_ascii=False, indent=2))
PY
```

Deve mostrar `ollama: true`, `chat_model_ready: true`,
`vectorstore.chunks > 0` e `graph.nodes > 0`.

## Fine-tuning (máquina com GPU)

```bash
python -m pipeline.build_finetune_dataset --augment-limit 200
python -m pipeline.train_lora --dry-run     # gera Modelfile e mostra config
python -m pipeline.train_lora               # treina
ollama create ict-questions -f data/finetune/Modelfile
```

Depois aponte `model.chat_model: ict-questions` em `config/settings.yaml` e
refaça `precompute_cache`.