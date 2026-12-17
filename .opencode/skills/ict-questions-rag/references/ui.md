# Interface (app.py)

## Estrutura

```
janela (1180x860, mínimo 940x680)
├── menu: Arquivo | Estudo | Editar | Tema | Idioma | Tutor IA
├── cabeçalho: "Questão i de n · nível · trilha", barra de progresso,
│              placar ✓/✗/%, botões de idioma e tema
├── cartão ENUNCIADO      (CTkTextbox somente leitura)
├── cartão ALTERNATIVAS   (até 4 linhas clicáveis com badge A/B/C/D)
├── painel de resposta (revelar/ocultar) → CTkTabview com 3 abas
│   ├── Explicação: veredito, resposta correta/sua, explicação curada
│   ├── Tutor IA:  status, 5 tarefas rápidas, resposta em streaming,
│   │              chips de fontes [1][2]…, fatos do grafo, campo de pergunta
│   └── Detalhes:  id, nível, trilha, gabarito, peso, editada?,
│                  trechos recuperados com score, conceitos do grafo
└── rodapé: Limpar seleção | Revelar resposta | ← Anterior | Próxima →
```

## Fluxo do Tutor IA

1. `ask_ai(task)` valida Ollama + questão atual, limpa a saída e dispara
   `AIWorker.ask` em uma **thread** — a interface nunca trava.
2. `AIWorker._run` itera o gerador de `RAGPipeline.answer(..., stream=True)` e
   publica eventos `delta`, `error`, `done`, `finished` em uma `queue.Queue`.
3. `_poll_ai_queue` (agendado a cada 60 ms com `root.after`) consome a fila e
   atualiza os widgets — só a thread principal toca no Tk.
4. `send_ai_question` usa a tarefa `free`: a pergunta vai anexada ao contexto e
   o histórico recente (últimas 8 mensagens) é reenviado.
5. `clear_ai_chat` zera saída, fatos, chips e histórico a cada troca de questão.

## Sinalizações na interface

| situação | o que aparece |
| --- | --- |
| resposta do cache semântico | status indica reuso + `ai_cache_hit` |
| modelo Offlline/indisponível | `ai_offline` com instrução `ollama serve` / `--pull` |
| sem documentos relevantes | `ai_no_context`, com contexto vazio explícito no prompt |
| fontes | chips `[1] Título` (máx. 6) + lista completa na aba Detalhes |
| fatos do grafo | blobo em `ai_facts_text` (aba Tutor IA) |

As fontes são clicáveis apenas visualmente; o detalhe com score e snippet fica
na aba **Detalhes**.

## Atalhos

| tecla | ação |
| --- | --- |
| `A` `B` `C` `D` | seleciona alternativa (ignorado com foco em campo de texto) |
| `Enter` | revela/oculta a resposta |
| `←` `→` | questão anterior/próxima |
| `Ctrl+L` | aba Tutor IA + foco no campo de pergunta |

## Menu Tutor IA

- **Ativar IA local** — liga/desliga a camada de IA sem reiniciar.
- **Configurações do modelo…** — modelo de chat, modelo de embeddings,
  temperatura, top-k do RAG e cache; grava em `config/settings.local.yaml`
  (aplicado imediato, sem restart).
- **Refazer contexto de IA desta questão** — limpa e recalcula o cache
  antecipatório em background.
- **Reconstruir base de conhecimento (documentos)** — explica os comandos de
  pipeline necessários.

## Configurações aplicadas em tempo real

`open_ai_settings` altera o objeto `Settings` em memória, chama `save_local()` e
sincroniza `pipeline.settings/model_conf/rag_conf/client/cache`. Nenhum campo do
`config/settings.yaml` versionado é sobrescrito.