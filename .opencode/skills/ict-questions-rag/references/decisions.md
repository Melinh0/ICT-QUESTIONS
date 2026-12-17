# Decisões de projeto

## Restrições do ambiente (dezembro/2026)

- Sem GPU NVIDIA; 28 núcleos de CPU e 31 GB de RAM. Inferência local em CPU.
- Ollama 0.6.0 já instalado; `qwen2.5:3b-instruct` (1.9 GB) escolhido por rodar
  bem em CPU. Embeddings usam `sentence-transformers` com
  `paraphrase-multilingual-MiniLM-L12-v2` (~4600 textos/s) — `nomic-embed-text`
  via Ollama fica como alternativa, mas leva ~8 s por texto nesta máquina.
- Nenhuma dependência de serviço externo de IA foi introduzida.

## Escolhas técnicas

| decisão | motivo |
| --- | --- |
| índice vetorial próprio (NumPy + JSONL) em vez de Chroma/FAISS | zero serviço, zero daemon, arquivos versionáveis e busca legível; a matriz (3847 x 384 floats = 6 MB) cabe confortavelmente em memória |
| extração de PDF com `pdftotext -layout` | já instalado, rápido, preserva colunas de comandos |
| DOCX/PPTX/XLSX com stdlib | evita `python-docx`/`python-pptx` no caminho crítico |
| vocabulário fechado de relações no KAG | extração por LLM em CPU é modesta; grafo consultável exige consistência |
| cache semântico em SQLite | consulta por varredura limitada (`max_entries`), TTL e contagem de reuso |
| prefixo de prompt congelado | reaproveita KV cache do Ollama entre chamadas |
| backup no formato legado | preserva o progresso de quem já usava a versão anterior do app |
| `config/settings.local.yaml` para preferências da UI | não suja o arquivo versionado; override tem precedência |

## O que foi descartado de propósito

- Pipeline antigo de extração via Copilot + Selenium (`pyautogui`, coordenadas
  de tela, `chromedriver`): foi removido do repositório nos commits anteriores e
  não foi reintroduzido — a extração agora é local e determinística.
- Pasta `ModeloHuawei` (scripts legados, scrapes JSON, `chromedriver`):
  descompactada em `data/documents/raw` para preservar o material original, mas
  excluída da indexação (`EXCLUDE_DIRS`).
- Banco vetorial em nuvem ou API de embeddings externos: conflita com o
  requisito de execução local.

## Riscos e limitações conhecidos

- Qualidade do texto de PDF varia por documento; comandos em colunas podem sair
  fora de ordem. Mitigação: `-layout` + limpeza de rodapé.
- Modelo 3B em CPU gera ~5-12 tokens/s: respostas longas levam de 20 a 60 s.
  Mitigação: `max_tokens` 700, streaming e CAG.
- O grafo de conhecimento é derivado de padrões + LLM e pode conter ruído;
  por isso ele **complementa** o RAG e nunca substitui a explicação curada.
- Nenhuma métrica de avaliação automática de qualidade de resposta foi
  implementada; a validação é manual (abas Detalhes/Fontes).