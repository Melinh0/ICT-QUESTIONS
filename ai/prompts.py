from __future__ import annotations

from typing import Dict, List, Optional

from core.models import Question, RetrievalResult

SYSTEM = {
    "pt": (
        "Você é um tutor de certificação HCIA Computing (openEuler, openGauss, Kunpeng). "
        "Responda SEMPRE em português do Brasil, de forma direta e didática.\n"
        "Regras obrigatórias:\n"
        "1. Use somente o contexto fornecido (documentos e fatos do grafo). "
        "Não invente comandos, caminhos, pacotes ou fatos.\n"
        "2. Sempre que usar informação de um documento, cite a fonte no formato [1], [2], "
        "exatamente como enumerado no contexto.\n"
        "3. Se o contexto não bastar, diga o que falta em uma frase e depois responda "
        "com o que é seguro afirmar.\n"
        "4. Comece pela conclusão em uma frase; depois detalhe em tópicos curtos.\n"
        "5. Comandos, pacotes e caminhos devem vir em `crase`. Não use markdown avançado, "
        "apenas listas com '-' e negrito com **.\n"
        "6. Seja conciso: no máximo 220 palavras."
    ),
    "en": (
        "You are a tutor for the HCIA Computing certification (openEuler, openGauss, Kunpeng). "
        "ALWAYS answer in English, in a direct and didactic way.\n"
        "Mandatory rules:\n"
        "1. Use only the provided context (documents and knowledge-graph facts). "
        "Never invent commands, paths, packages or facts.\n"
        "2. Whenever you use information from a document, cite the source as [1], [2], "
        "exactly as enumerated in the context.\n"
        "3. If the context is insufficient, state what is missing in one sentence, then "
        "answer with what is safe to assert.\n"
        "4. Start with a one-sentence conclusion, then short bullet points.\n"
        "5. Commands, packages and paths go in `backticks`. No advanced markdown: only '-' "
        "lists and **bold**.\n"
        "6. Be concise: at most 220 words."
    ),
}

TASKS = {
    "explain": {
        "pt": "Explique o enunciado desta questão em linguagem simples, definindo os termos técnicos.",
        "en": "Explain the statement of this question in plain language, defining the technical terms.",
    },
    "correct": {
        "pt": "Por que a alternativa correta está correta? Justifique com base no contexto.",
        "en": "Why is the correct alternative right? Justify using the context.",
    },
    "wrong": {
        "pt": "Por que as demais alternativas estão erradas? Uma linha para cada letra.",
        "en": "Why are the other alternatives wrong? One line per letter.",
    },
    "example": {
        "pt": "Dê um exemplo prático de linha de comando relacionado à questão, com explicação curta.",
        "en": "Give a practical command-line example related to the question, with a short explanation.",
    },
    "commands": {
        "pt": "Liste os comandos e arquivos de configuração diretamente relacionados à questão.",
        "en": "List the commands and configuration files directly related to the question.",
    },
}

def system_prompt(language: str = "pt") -> str:
    return SYSTEM.get(language, SYSTEM["pt"])

def task_prompt(task: str, language: str = "pt") -> str:
    entry = TASKS.get(task, TASKS["explain"])
    return entry.get(language, entry["pt"])

def format_context(retrieval: RetrievalResult, max_chars: int = 6000) -> str:
    blocks: List[str] = []
    used = 0
    for citation in retrieval.citations:
        chunk = (
            retrieval.chunks[citation.ref - 1]
            if 0 < citation.ref <= len(retrieval.chunks)
            else None
        )
        text = (chunk or {}).get("text", citation.snippet)
        block = (
            f"[{citation.ref}] {citation.title} "
            f"({citation.language}, p. {citation.page_start})\n{text.strip()}"
        )
        if used + len(block) > max_chars and blocks:
            break
        blocks.append(block)
        used += len(block)

    facts = [fact for fact in retrieval.graph_facts if fact]
    if facts:
        blocks.append("FATOS DO GRAFO DE CONHECIMENTO:\n- " + "\n- ".join(facts))
    return "\n\n".join(blocks)

def format_question(question: Question, show_answer: bool = False) -> str:
    lines = [
        f"ENUNCIADO: {question.text_en}",
        "",
        "ALTERNATIVAS:",
    ]
    for letter, alternative in question.alternatives.items():
        marker = " (correta)" if show_answer and letter == question.correct_answer else ""
        lines.append(f"{letter}) {alternative.text}{marker}")
    if show_answer and question.correct_answer:
        lines.append("")
        lines.append(f"GABARITO: {question.correct_answer}")
    return "\n".join(lines)

def build_messages(
    question: Question,
    retrieval: RetrievalResult,
    task: str = "explain",
    language: str = "pt",
    show_answer: bool = True,
    history: Optional[List[Dict[str, str]]] = None,
) -> List[Dict[str, str]]:
    context = format_context(retrieval)
    parts = []
    if task and task != "free":
        parts.extend([task_prompt(task, language), ""])
    parts.append(format_question(question, show_answer=show_answer))
    if context:
        parts.extend(["", "CONTEXTO DOS DOCUMENTOS:", context])
    else:
        parts.extend(
            ["", "CONTEXTO DOS DOCUMENTOS: (nenhum trecho relevante encontrado)"]
        )

    user_content = "\n".join(parts)
    messages = [{"role": "system", "content": system_prompt(language)}]
    for item in (history or [])[-6:]:
        messages.append({"role": item["role"], "content": item["content"]})
    messages.append({"role": "user", "content": user_content})
    return messages
