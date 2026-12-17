# Arquitetura

## 1. `core/`

### `config.py`
`Settings` carrega `config/settings.yaml` sobre `DEFAULTS` e aplica overrides de
ambiente `ICT_SEÇÃO__CHAVE`. Métodos: `section(nome)`, `get("a.b")`,
`set("a.b", v)`, `path("data.x")` (resolve relativo à raiz), `with_overrides(rag__top_k=4)`.

### `models.py`
`Question` (id, text_en, alternatives, correct_answer, explanation, level, track,
has_answer, has_multiple_answers, weight, checked, was_correct),
`Alternative`, `Citation` (ref, doc_id, title, source_file, page_start,
page_end, language, snippet, score), `RetrievalResult` (query, chunks,
citations, graph_facts, from_cache, cached_answer).

### `store.py`
`QuestionStore.load()` lê o fixture Django e reconstrói as questões; alternativas
recebem letras A/B/C… na ordem do fixture e `correct_answer` é a primeiro
`is_correct`. `save_backup(user_answers, performance, theme, language)` e
`load_backup()` mantêm **exatamente** o formato legado de `backup/study_backup.json`
(`user_answers` com chaves string, `performance`, `questions_modified`), para não
perder progresso de quem já usava a versão anterior. `apply_backup(data)` e
`recompute_performance(user_answers)` reconstituem acertos/erros.

### `textutil.py`
`normalize` (NFKC, remove controles), `collapse_whitespace`, `words`,
`detect_language` (heurística de pistas pt/en), `token_set`, `snippet`,
`slugify`, `split_sentences`.

### `i18n.py`
Dicionário `UI` com inglês e português mais `translate(idioma, chave, **kw)`.
Chaves novas da UI de IA: `menu_ai`, `tab_explanation`, `tab_ai`, `tab_details`,
`ai_*`, `settings_*`, `details_*`, `ingest_*`.

## 2. `ai/`

### `ollama_client.py`
`OllamaClient` = HTTP em `127.0.0.1:11434`. `chat()` (stream opcional),
`generate()`, `embed()` em lote via `/api/embed` (fallback `/api/embeddings`),
`is_available()`, `list_models()`, `has_model()`. Erros viram `OllamaUnavailable`.

### `embeddings.py`
Dois backends intercambiáveis atrás da interface `Embedder` (`embed`, `embed_one`,
`name`, `dimension`):

- `SentenceEmbedder` — `sentence-transformers` com
  `paraphrase-multilingual-MiniLM-L12-v2` (384 dims). Padrão: ~4600 textos/s em
  CPU, multilíngue (serve os documentos em português).
- `OllamaEmbedder` — `nomic-embed-text` (768 dims) via API do Ollama, sem
  instalação extra, porém ~8 s por texto em CPU.

`create_embedder(settings)` escolhe por `model.embedding_provider`
(`sentence` | `ollama`). **O índice guarda o modelo usado em `index.json`:
trocar de provedor exige `build_vectorstore --force`.**

### `chunking.py`
`Document` (doc_id, title, source_file, kind, language, tags, pages[list],
sections, meta) ↔ `to_dict/from_dict` (formato de `data/documents/text/*.json`).
`chunk_document(doc, chunk_chars=1200, overlap=160)` percorre as páginas,
acumula parágrafos até o tamanho alvo, detecta títulos de seção por linha curta
em maiúsculas e descarta chunks com menos de 120 caracteres. Cada `Chunk` guarda
`page_start/page_end`, `section`, `language` e `meta` — é o que permite citar
“documento + página” na resposta.

### `vectorstore.py`
`VectorStore(directory, embedder, embedding_model)` persiste:
- `index.json` — modelo, dimensão, contagem, documentos, timestamp;
- `matrix.npy` — matriz `float32` normalizada L2 (produto escalar = cosseno);
- `chunks.jsonl` — metadados + texto de cada chunk.

O `embedder` vem de `ai/embeddings.py` (`SentenceEmbedder` por padrão,
`OllamaEmbedder` como alternativa). Trocar de provedor exige reconstruir o índice.

`build(docs, chunk_chars, overlap, progress)` embeda em lotes de 16 e grava.
`search(query, top_k, min_score, hybrid, language, tags)` pontua
`0.72·cosseno + 0.28·overlap lexical`, devolve dicts com `score`. O cache de
tokens por posição (`_tokens_at`) evita reprocessar texto a cada consulta.
`stats()` resume chunks/documentos/idiomas.

### `kag.py`
`KnowledgeGraph(path, client)` com `nodes` (id → name, type, aliases, docs,
mentions) e `edges` (source, relation, target, evidence, doc_id, page, docs).
Vocabulário fechado em `RELATIONS` (`manages, installs, belongs_to, depends_on,
configures, defines, located_in, type_of, related_to`) com rótulos pt/en, e
`TYPE_LABELS` (`command, package, service, path, file, protocol, concept,
option, port`).

Extração híbrida:
- `_ingest_chunk_rules` — unidades systemd, caminhos `/etc|/var|…`, pacotes por
  prefixo conhecido, linhas de comando com whitelist (`systemctl start sshd`,
  `dnf install …`), definições “X is a …”, relação comando↔caminho↔serviço.
- `_ingest_chunk_llm` — prompt de sistema exige JSON com vocabulário controlado;
  `_parse_json_loose` extrai o primeiro objeto da resposta.

Consulta: `find_entities(text)` casa tokens e nomes/aliases (ids normalizados),
`neighbors(node_id, hops)` faz BFS bidirecional, `facts_for(text, language,
max_hops, max_facts)` renderiza `origem —→ destino` no idioma da resposta,
`related_concepts(text)` lista nomes+tipos para a aba Detalhes.

### `cag.py`
`ResponseCache(db_path, client, similarity, max_entries, ttl_days, enabled)` —
tabela SQLite `responses(query, lang, model, answer, embedding, hits, created,
last_used)`; `lookup()` varre até `max_entries` linhas, normaliza e compara
cosseno, ignorando entradas mais velhas que `ttl_days`; `store()` grava e poda
por volume.
`PrefixFreezer` congela a mensagem de sistema (só troca se as instruções
mudarem) para o Ollama reutilizar o prefixo/KV cache.
`QuestionContextCache(path)` guarda `data/cache/questions_cache.json`
(questão → chunks, citações, fatos, timestamp).

### `prompts.py`
`SYSTEM[pt|en]` com regras fixas (só usar contexto, citar `[n]`, concluir
primeiro, escopo máx. 220 palavras), `TASKS` com as cinco tarefas rápidas,
`format_context` (numera `[1] título (idioma, p. N)` + fatos do grafo),
`format_question` (destaca o gabarito quando `show_answer`), `build_messages`
(system congelado + histórico curto + usuário).

### `rag.py`
`RAGPipeline(settings)` compõe client, store, graph, cache, freezer e
`question_cache`. `model_available()`, `embeddings_available()`, `health()`
(dict completo para diagnóstico), `is_ready()`. `retrieve(question, top_k,
use_cache)` usa o cache antecipatório quando disponível. `answer(...)` devolve
dict com `answer, citations, graph_facts, from_cache, cache_score` ou gerador de
eventos (`delta`, `error`, `done`) no modo streaming. `_cache_key` normaliza a
pergunta em até 800 caracteres. `precompute_questions(questions, progress)`
preenche o cache antecipatório.

### `finetune.py`
`curated_examples(questions)` converte as explicações revisadas em exemplos
(messages/system/user/assistant); `generated_examples(pipeline, questions,
limit, tasks)` cria variações com o modelo local citando o contexto RAG/KAG;
`write_dataset(examples, output, val_ratio)` grava `*.train.jsonl`, `*.val.jsonl`
e `dataset_stats.json`; `build_dataset(settings, questions, augment,
augment_limit, language)` orquestra; `training_config(settings)` devolve os
parâmetros LoRA.

## 3. `pipeline/`

| script | função |
| --- | --- |
| `setup_models.py` | checa/baixa `qwen2.5:3b-instruct` e `nomic-embed-text` (só necessário com `embedding_provider: ollama`) |
| `extract_documents.py` | ZIP → `data/documents/text/*.json` + `index.json` + `manifest.json` |
| `build_vectorstore.py` | chunks → embeddings → `data/vectorstore` |
| `build_kgraph.py` | padrões + LLM → `data/knowledge/graph.json` |
| `precompute_cache.py` | contexto de todas as questões → `data/cache` |
| `build_finetune_dataset.py` | dataset SFT → `data/finetune` |
| `train_lora.py` | treino LoRA (GPU) + `Modelfile` para `ollama create` |

### Contrato de `data/documents/text/*.json`
```json
{
  "doc_id": "07-system-management",
  "title": "System Management",
  "source_file": "07 System Management.pdf",
  "kind": "pdf", "language": "en",
  "tags": ["openeuler", "rede"],
  "pages": ["texto da página 1", "…"],
  "sections": [],
  "meta": {"sha1": "…", "size_bytes": 1, "page_count": 66}
}
```

### Regras da extração
- PDF: `pdftotext -layout`, paginação por `\f`.
- DOCX/PPTX/XLSX: stdlib/`python-docx`; linhas agrupadas em “páginas” artificiais
  para a citação permanecer estável.
- `EXCLUDE_DIRS` ignora `ModeloHuawei`, `chromedriver_win32`, `__MACOSX`
  (pipeline legado de Copilot, binários Windows e scrapes duplicados).
- Zips aninhados são expandidos em `_unzip_<nome>/`.
- Deduplicação por `sha1` do texto normalizado, mantendo o nome mais limpo
  (`manifest.json → duplicates`).
- Título sem prefixos hash (`b2237a51…_`), sem “(PC Edition)”, com fallback para
  a primeira linha útil do documento.
- Etiquetas por regras em `TAG_RULES` (openeuler, opengauss, kunpeng, iot, lab,
  teoria, documentacao, traduzido, hcia, hcip, samba, cli, armazenamento, rede,
  usuarios).
- Documentos com menos de 400 caracteres são descartados.

## Ciclo de vida dos dados

```
ZIP ──extract_documents──► text/*.json ──build_vectorstore──► matrix.npy + chunks.jsonl
                                    └───build_kgraph───────► graph.json
questões ──precompute_cache──► questions_cache.json ─┐
                                                     ├─► app.py (tutor IA)
questões ──build_finetune_dataset──► sft_dataset.*.jsonl ─► train_lora (GPU) ─► Modelfile
```