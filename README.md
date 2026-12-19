# ICT-QUESTIONS

App de estudo para questões de certificação **HCIA Computing** (openEuler,
openGauss, Kunpeng) com **tutor de IA 100% local**: modelo pequeno via Ollama,
banco vetorial persistido, grafo de conhecimento e caches — nada de serviços
externos de IA.

A interface mantém o modelo original de estudo (enunciado, alternativas,
gabarito, explicação, busca, estatísticas, temas, português/inglês) e ganha uma
aba **Tutor IA** que explica cada questão com base nos documentos oficiais,
citando fonte e página.

O tutor combina três técnicas para potencializar as respostas do modelo:

- **RAG — Retrieval-Augmented Generation**: quebra os documentos em chunks, gera
  embeddings locais e consulta a base vetorial a cada pergunta. Bom para bases
  grandes, atualizações frequentes e citações.
- **CAG — Cache-Augmented Generation**: antecipa ou reutiliza conhecimento em
  cache (respostas equivalentes, prefixo de prompt e contexto pré-computado)
  para cortar latência. Fica limitado pelo tamanho da janela de contexto e pelo
  risco de dado defasado.
- **KAG — Knowledge-Augmented Generation**: organiza entidades, atributos e
  relações em grafo para consultas multi-hop, desambiguação e rastreabilidade.
  Exige mais trabalho de modelagem e manutenção.

## Início rápido

```bash
python3 -m venv .venv
.venv/bin/pip install -r requirements.txt

ollama serve                                   # se ainda não estiver rodando
.venv/bin/python -m pipeline.setup_models --pull

.venv/bin/python -m pipeline.extract_documents      # ZIP -> texto normalizado
.venv/bin/python -m pipeline.build_vectorstore      # embeddings -> banco vetorial
.venv/bin/python -m pipeline.build_kgraph           # grafo de conhecimento
.venv/bin/python -m pipeline.precompute_cache       # contexto de cada questão
.venv/bin/python -m pipeline.precompute_translations # cache de tradu??es (CAG/RAG/KAG)

.venv/bin/python app.py                           # abre a interface
```

Diagnóstico completo (dependências, modelos, índice, grafo, caches):

```bash
.venv/bin/python -m pipeline.health
```

## Como funciona

```
ZIP ──extract_documents──► data/documents/text ──build_vectorstore──► data/vectorstore
                                        └────────build_kgraph──────► data/knowledge/graph.json
questões ──precompute_cache──► data/cache/questions_cache.json ─┐
                                                               ├─► app.py (Tutor IA)
questões ──build_finetune_dataset──► data/finetune ──train_lora──► Modelfile
```

| técnica | o que faz | onde |
| --- | --- | --- |
| **RAG (Retrieval-Augmented Generation)** | quebra documentos em chunks, gera embeddings locais e consulta a base vetorial a cada pergunta, recuperando os trechos mais relevantes com citação de documento e página. Ideal para bases grandes e atualizações frequentes | `ai/vectorstore.py`, `ai/chunking.py`, `pipeline/build_vectorstore.py` |
| **CAG (Cache-Augmented Generation)** | reutiliza conhecimento em cache para cortar latência: respostas semanticamente idênticas voltam do cache (SQLite), o prefixo do prompt fica congelado para reaproveitar o KV cache do Ollama e o contexto de todas as questões é pré-computado | `ai/cag.py`, `pipeline/precompute_cache.py` |
| **KAG (Knowledge-Augmented Generation)** | organiza entidades (comandos, pacotes, serviços, caminhos, conceitos), atributos e relações em grafo, permitindo consultas multi-hop, desambiguação e rastreabilidade de cada afirmação | `ai/kag.py`, `pipeline/build_kgraph.py` |
| **Fine-tuning (SFT + LoRA)** | monta o dataset de ajuste a partir das questões já explicadas e treina um adaptador LoRA sobre o modelo base (em máquina com GPU) | `ai/finetune.py`, `pipeline/train_lora.py` |

## Estrutura

```
app.py                interface (CustomTkinter)
core/                 configuração, banco de questões, i18n, utilidades
ai/                   cliente Ollama, chunking, banco vetorial, KAG, CAG, prompts, RAG, fine-tuning
pipeline/             extração de documentos, índice vetorial, grafo, cache, dataset, treino, diagnóstico
config/settings.yaml  configuração versionada
data/documents/raw    ZIP descompactado (não versionado)
data/documents/text   documentos normalizados (versionado)
data/vectorstore      índice vetorial (regenerável)
data/knowledge        grafo de conhecimento
data/cache            caches (regeneráveis)
data/finetune         dataset SFT e Modelfile
tests/                testes de unidade
```

A documentação detalhada — arquitetura, conceitos, runbook, interface e decisões
— vive no skill do projeto: `.opencode/skills/ict-questions-rag/`.

## Interface

- **Explicação** — veredito, gabarito e explicação curada (editável).
- **Tutor IA** — cinco tarefas rápidas (explicar enunciado, por que a correta
  está certa, por que as erradas estão erradas, comandos relacionados, exemplo
  prático), campo de pergunta livre, resposta em streaming, chips de fontes e
  fatos do grafo.
- **Detalhes** — metadados da questão, trechos recuperados com score e
  conceitos relacionados.

Atalhos: `A`–`D` respondem, `Enter` revela a resposta, `←`/`→` navegam,
`Ctrl+L` foca o tutor.

Configurações do modelo (modelo de chat, embeddings, temperatura, top-k, cache)
ficam em **Tutor IA → Configurações do modelo** e são salvas em
`config/settings.local.yaml`.

## Testes

```bash
.venv/bin/python -m pytest tests/ -q
```

## Fine-tuning (máquina com GPU)

```bash
python -m pipeline.build_finetune_dataset --augment-limit 200
python -m pipeline.build_translation_dataset --limit 200   # SFT de tradu??o (RAG/KAG/CAG)
python -m pipeline.train_lora --dry-run     # gera o Modelfile
python -m pipeline.train_lora               # treina
ollama create ict-questions -f data/finetune/Modelfile
```

Depois aponte `model.chat_model: ict-questions` em `config/settings.yaml` e rode
`pipeline.precompute_cache`.