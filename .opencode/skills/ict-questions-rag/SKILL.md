---
name: ICT-QUESTIONS RAG/KAG/CAG
description: >
  Use this skill whenever building, extending, debugging or running the
  ICT-QUESTIONS study app or any of its AI pipelines (document extraction,
  vector store, knowledge graph, caches, fine-tuning dataset, UI). It encodes
  the architecture, conventions, data contracts and runbook of this repository.
  Trigger on: questoes, explicacoes, RAG (Retrieval-Augmented Generation),
  CAG (Cache-Augmented Generation), KAG (Knowledge-Augmented Generation),
  Chroma/vectorstore, Ollama, qwen, nomic-embed, fine-tuning LoRA, app.py,
  pipeline/, data/.
metadata:
  opencode/autoinvoke: true
---

# ICT-QUESTIONS — arquitetura e operação

App de estudo para questões HCIA Computing (openEuler / openGauss / Kunpeng)
com tutor de IA **100% local**: modelo pequeno via Ollama, banco vetorial
persistido, grafo de conhecimento e caches. Nenhuma chamada a serviços externos
de IA.

## Convenções obrigatórias do código

1. **Sem comentários internos e sem docstrings**. A documentação vive neste
   skill (`references/`). O código deve ser legível por nomes explícitos,
   funções curtas e tipos. Exceções: `# type: ignore`, `# noqa`, shebang e linha
   de encoding.
2. Caminhos sempre relativos à raiz do projeto e resolvidos por
   `Settings.path("seção.chave")` — nunca `Path(__file__)` espalhado.
3. Toda configuração tem default em `core/config.py::DEFAULTS` e pode ser
   sobrescrita por `config/settings.yaml` ou `ICT_SEÇÃO__CHAVE` no ambiente.
4. Falhas de IA são degradação suave: o app continua funcionando sem o Ollama,
   sem índice vetorial e sem grafo.
5. Impresssões de pipeline usam prefixo `[módulo]` e nunca derrubam o processo.

## Mapa do repositório

```
app.py                     UI (CustomTkinter) + controle de estudo
core/                      config, store de questões, i18n, utilidades de texto
ai/                        ollama_client, chunking, vectorstore, kag, cag, prompts, rag, finetune
pipeline/                  scripts de dados (extração, índice, grafo, cache, dataset, treino)
config/settings.yaml       configuração versionada
data/documents/raw/        ZIP descompactado (gitignored)
data/documents/text/       documentos normalizados (versionado)
data/vectorstore/          índice vetorial persistido (gitignored, regenerável)
data/knowledge/graph.json  grafo de conhecimento (versionado)
data/cache/                cache semântico + contexto pré-computado (gitignored)
data/finetune/             dataset SFT + Modelfile do adaptador
.opencode/skills/          esta documentação
```

## Fluxo de uma pergunta ao tutor

1. `RAGPipeline.answer()` monta a chave de cache (`tarefa|idioma|enunciado|gabarito`).
2. `ResponseCache.lookup()` compara o embedding da chave com as perguntas já
   respondidas — similaridade ≥ `cag.similarity` devolve a resposta cacheada.
3. `VectorStore.search()` faz busca híbrida (cosseno 0.72 + lexical 0.28) e
   devolve os chunks com página, seção, idioma e score.
4. `KnowledgeGraph.facts_for()` encontra as entidades do enunciado/alternativas
   e expande até `kag.max_hops` arestas, gerando fatos legíveis.
5. `build_messages()` monta system prompt congelado + enunciado + contexto
   numerado `[1] [2]…`; o modelo responde com citações rastreáveis.
6. A resposta é gravada no cache semântico e exibida com streaming na UI.

## Ordem correta de execução (substitui qualquer docstring removida)

```bash
python -m pipeline.setup_models --pull      # garere qwen2.5:3b-instruct + nomic-embed-text
python -m pipeline.extract_documents        # ZIP -> data/documents/text
python -m pipeline.build_vectorstore        # texto -> chunks -> embeddings -> data/vectorstore
python -m pipeline.build_kgraph             # texto -> entidades/relações -> data/knowledge
python -m pipeline.precompute_cache         # contexto de todas as questões -> data/cache
python -m pipeline.build_finetune_dataset   # questões + contexto -> dataset SFT
python app.py                               # sobe a interface
```

## Referências

- `references/architecture.md` — módulos, classes, contratos de dados, ciclo de vida.
- `references/rag-cag-kag.md` — como cada técnica está implementada e seus limites.
- `references/runbook.md` — comandos, regeneração, sintomas de falha e correções.
- `references/ui.md` — estrutura da interface, widgets novos e atalhos de teclado.