#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""Testes de fumaça da interface (requerem display gráfico).

    python -m pytest tests/test_app.py -q

Sem DISPLAY, os testes são ignorados automaticamente.
"""

from __future__ import annotations

import os
import sys
from pathlib import Path

sys.path.insert(0, str(Path(__file__).resolve().parent.parent))

import pytest

customtkinter = pytest.importorskip("customtkinter")

from core.i18n import UI, translate  # noqa: E402
from core.store import QuestionStore  # noqa: E402

REQUIRES_DISPLAY = pytest.mark.skipif(
    not os.environ.get("DISPLAY"), reason="sem display gráfico disponível"
)


def test_i18n_keys_are_complete():
    english = UI["english"]
    portuguese = UI["portuguese"]
    assert set(english) == set(portuguese), "chaves divergentes entre idiomas"
    for table in (english, portuguese):
        for key in ("title", "question_of", "ai_placeholder", "settings_model"):
            assert key in table


def test_translate_formats_placeholders():
    assert translate("portuguese", "question_of", i=1, n=10) == "Questão 1 de 10"
    assert translate("english", "score", c=1, w=2, p="33.3")
    assert translate("portuguese", "chave_inexistente") == "chave_inexistente"


def test_store_loads_real_question_bank():
    store = QuestionStore()
    questions = store.load()
    assert len(questions) > 100
    first = questions[0]
    assert first.text_en
    assert first.alternatives, "questão sem alternativas"
    assert first.correct_answer in first.alternatives


@REQUIRES_DISPLAY
def test_app_builds_and_renders():
    import tkinter as tk

    import app as app_module

    root = customtkinter.CTk()
    try:
        study = app_module.StudyApp(root)
        root.update()
        assert study.questions
        assert study.counter_label.cget("text")
        study.select_alternative("A")
        study.reveal_answer()
        root.update()
        study.next_question()
        study.previous_question()
        study.hide_answer()
        assert study.ai_status()
        study._refresh_details_tab()
        assert study.detail_labels["details_level"].cget("text")
    finally:
        root.destroy()