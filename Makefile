PY = .venv/bin/python

.PHONY: help setup models extract vectorstore kgraph cache dataset test health app \
        rebuild clean distclean

help:
	@echo "alvos disponíveis:"
	@echo "  setup        - instala dependências no .venv"
	@echo "  models       - baixa os modelos locais no Ollama"
	@echo "  extract      - extrai os documentos do ZIP para data/documents/text"
	@echo "  vectorstore  - constrói o banco vetorial (RAG)"
	@echo "  kgraph       - constrói o grafo de conhecimento (KAG)"
	@echo "  cache        - pré-computa o contexto das questões (CAG)"
	@echo "  dataset      - gera o dataset de fine-tuning"
	@echo "  rebuild      - extract + vectorstore + kgraph + cache"
	@echo "  test         - roda os testes"
	@echo "  health       - diagnóstico do ambiente"
	@echo "  app          - inicia a interface"

setup:
	python3 -m venv .venv
	.venv/bin/pip install -r requirements.txt

models:
	$(PY) -m pipeline.setup_models --pull

extract:
	$(PY) -m pipeline.extract_documents

vectorstore:
	$(PY) -m pipeline.build_vectorstore --force

kgraph:
	$(PY) -m pipeline.build_kgraph

cache:
	$(PY) -m pipeline.precompute_cache

dataset:
	$(PY) -m pipeline.build_finetune_dataset

rebuild: extract vectorstore kgraph cache

test:
	$(PY) -m pytest tests/ -q

health:
	$(PY) -m pipeline.health

app:
	$(PY) app.py

clean:
	rm -rf .pytest_cache **/__pycache__

distclean: clean
	rm -rf data/vectorstore data/cache config/settings.local.yaml