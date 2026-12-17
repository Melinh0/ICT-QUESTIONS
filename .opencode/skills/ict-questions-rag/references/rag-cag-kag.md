# RAG, CAG e KAG neste projeto

## RAG — Retrieval-Augmented Generation

**O que é:** quebrar documentos em chunks, gerar embeddings e consultar a base a
cada pergunta. Bom para bases grandes, atualizações frequentes e citações.

**Como está implementado**

| etapa | onde | detalhe |
| --- | --- | --- |
| extração | `pipeline/extract_documents.py` | PDF/DOCX/PPTX/XLSX/TXT → páginas limpas |
| chunking | `ai/chunking.py` | ~1200 chars, overlap 160, detecção de seção, mínimo 80 chars |
| embeddings | `ai/embeddings.py` | `paraphrase-multilingual-MiniLM-L12-v2` (384 dims) por padrão; `nomic-embed-text` via Ollama como alternativa |
| índice | `ai/vectorstore.py` | `matrix.npy` + `chunks.jsonl` + `index.json` em `data/vectorstore` |
| busca | `VectorStore.search` | híbrida: `0.72·cosseno + 0.28·overlap lexical`, `min_score` 0.18 |
| contexto | `ai/prompts.py` | blocos `[n] título (idioma, p. N)` + texto do chunk |
| geração | `ai/rag.py` + `ai/prompts.py` | modelo local com citações obrigatórias |

**Atualização da base:** adicione documentos em `data/documents/raw` e rode
`extract_documents` + `build_vectorstore` (e `build_kgraph`). Nada é
reindexado em tempo de execução — o índice é arquivo, versionável e barato de
refazer.

**Limites conhecidos:** um único índice para todos os assuntos (sem roteamento
por trilha); sem reranker cruzado (a ordenação é por score híbrido); chunks de
PDF convertido podem carregar ruído de layout.

## CAG — Cache-Augmented Generation

**O que é:** antecipar ou reutilizar conhecimento em cache para cortar latência.
Fica limitado pelo tamanho da janela e pelo risco de dado defasado.

**Três camadas implementadas**

1. **Cache semântico de respostas** (`ResponseCache`): embedding da pergunta ×
   embeddings das perguntas já respondidas em SQLite; similaridade ≥ 0.93
   devolve a resposta sem chamar o modelo. TTL de 90 dias e poda por 4000
   entências evitam defasagem; `hits` mostra o reaproveitamento.
2. **Congelamento de prefixo / KV cache** (`PrefixFreezer`): a mensagem de
   sistema é sempre idêntica e o `keep_alive` de 30 min mantém o modelo
   carregado, então o Ollama reutiliza o prefixo processado. Variar a
   instrução de sistema reinicia o aproveitamento — por isso ela é congelada por
   idioma, não por pergunta.
3. **Pré-computação antecipatória** (`QuestionContextCache`): o contexto RAG/KAG
   de cada uma das questões é calculado uma vez (`precompute_cache`) e salvo;
   abrir uma questão na interface não faz busca vetoral nem consulta ao grafo.

**Limites conhecidos:** só a pergunta é comparada (não a resposta), então
mudanças no gabarito ou em documentos exigem limpar o cache; o cache semântico
ocupa disco proporcional ao número de perguntas.

## KAG — Knowledge-Augmented Generation

**O que é:** organizar entidades, atributos e relações em grafo para consultas
multi-hop, desambiguação e rastreabilidade. Exige mais modelagem e manutenção.

**Como está implementado**

- Extração híbrida: padrões textuais determinísticos + LLM local com
  vocabulário controlado (`RELATIONS`, `TYPE_LABELS`).
- Persistência em `data/knowledge/graph.json` (`nodes` + `edges` versionáveis).
- Consulta: `find_entities` (tokens, nomes e aliases) → `neighbors` (BFS
  bidirecional até 2 hops) → `facts_for` renderizado no idioma da resposta.
- Uso na geração: fatos entram no prompt como bloco separado e na aba
  **Detalhes** como “conceitos relacionados”.

**Exemplo de multi-hop**
Pergunta sobre `openssh-askpass` → nós `openssh` (comando), `openssh-askpass`
(pacote), `openssh-server` (pacote), `sshd` (serviço), `/etc/ssh/sshd_config`
(caminho) → fatos `openssh —depende de→ openssh-server`, `systemctl —gerencia→
sshd`, `systemctl —está configurado em→ /etc/ssh/sshd_config`.

**Limites conhecidos:** precisão da extração por LLM em CPU é modesta (por isso
o vocabulário é fechado e as relações são validadas contra nós existentes);
o grafo não é reconciliado entre sinônimos automaticamente.

## Como as três se combinam

```
pergunta
  ├─ CAG: resposta cacheada?            → devolve direto (badge "cache")
  ├─ RAG: chunks relevantes             → [1] [2] com documento e página
  ├─ KAG: fatos multi-hop das entidades → bloco "FATOS DO GRAFO"
  └─ LLM local (qwen2.5:3b-instruct)    → resposta com citações
```

Se qualquer etapa faltar (sem Ollama, sem índice, sem grafo), o app degrada com
mensagem explícita em vez de falhar.