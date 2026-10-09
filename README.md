# ICT-QUESTIONS

Aplicação desktop para estudo de questões de certificação HCIA Computing.

## Descrição

App em Python (CustomTkinter) com 695 questões de múltipla escolha, gabaritos e explicações em português.

**Interface redesenhada para foco e conforto:**
- Tema claro e **modo escuro** (padrão) com toggle instantâneo
- Seleção de alternativa por clique na linha inteira + teclas **A/B/C/D**
- Fluxo "responder → revelar": o gabarito e explicação só aparecem quando você clica em **Revelar resposta** (ou `Enter`)
- Feedback visual imediato: alternativa correta em verde, sua resposta errada em vermelho
- Barra de menus discreta: Arquivo / Estudo / Editar / Tema / Idioma
- Barra de progresso e estatísticas no cabeçalho
- Atalhos de teclado para estudo fluido

**Funcionalidades:**
- Navegação entre questões com busca por texto (enunciado, tradução e alternativas)
- Alternância de idioma Português/Inglês (tradução via Google Translate, feita sob demanda com cache; falha gracefully para inglês se offline)
- Exibição de resposta correta e explicação detalhada
- Edição do gabarito e da explicação dentro do app
- Estatísticas de desempenho (acertos, erros, progresso, questões não respondidas)
- Backup automático do progresso em `backup/study_backup.json` (inclui tema preferido)

## Requisitos

- Python 3.10+
- Conexão com internet (para tradução)

## Instalação

```bash
git clone https://github.com/seu-usuario/ICT-QUESTIONS.git
cd ICT-QUESTIONS
python -m venv .venv
.venv\Scripts\activate      # Windows
pip install -r requirements.txt
```

## Uso

```bash
python app.py
```

O app encontra o arquivo de questões em `questoes_explicadas/explicacoes_completas.json` (versionado). Os caminhos são resolvidos a partir da localização do script — pode rodar de qualquer diretório.

## Atalhos de teclado

| Tecla | Ação |
|-------|------|
| **A / B / C / D** | Seleciona a alternativa correspondente |
| **Enter** | Revela / oculta a resposta e explicação |
| **← / →** | Questão anterior / próxima |
| **Esc** | Fecha diálogos (busca, estatísticas, edição) |

## Estrutura

```
ICT-QUESTIONS/
├── app.py                          # Aplicação principal (Tkinter)
├── questoes_explicadas/
│   └── explicacoes_completas.json  # Banco de questões (695 questões)
├── backup/
│   └── study_backup.json           # Progresso do estudo (gerado, não versionado)
├── requirements.txt
└── README.md
```

## Formato dos dados

As questões seguem o formato de fixture Django (`questions.Question` + `alternatives.Alternative`):

```json
[
  {
    "model": "questions.Question",
    "pk": 1,
    "fields": {
      "text": "Question text...",
      "level": "HCIA",
      "track": "Computing",
      "has_answer": true,
      "weight": 1,
      "explicacao": "Explicação em português"
    }
  },
  {
    "model": "alternatives.Alternative",
    "pk": 1,
    "fields": {
      "question": 1,
      "text": "Alternative text...",
      "is_correct": true
    }
  }
]
```

## Solução de problemas

**`ModuleNotFoundError: No module named 'tkinter'`** — no Linux: `sudo apt-get install python3-tk`. No Windows com o Python oficial, o Tkinter já vem incluído.

**Tradução não funciona** — é preciso conexão com internet; o app usa a API gratuita do Google Translate via `deep-translator`.

## Licença

Projeto de estudos pessoais para certificação HCIA Computing.