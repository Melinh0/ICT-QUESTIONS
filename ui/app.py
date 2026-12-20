from __future__ import annotations

import queue
import tkinter as tk
from tkinter import messagebox
from typing import Any, Dict, List, Optional

import customtkinter as ctk

from core.config import Settings
from core.i18n import translate
from core.models import Question
from core.store import QuestionStore
from core.translation import TranslationService
from ui.ai_worker import AIWorker
from ui.components.ai_chat import AIChatPanel
from ui.components.answer_panel import AnswerPanel
from ui.components.dialogs import (
    edit_answer,
    edit_explanation,
    manual_ingest,
    open_ai_help,
    open_ai_settings,
    open_search,
    open_stats,
    open_unanswered,
)
from ui.components.question_card import QuestionCard
from ui.theme import FONT

try:
    from ai.rag import RAGPipeline

    AI_IMPORT_ERROR = ""
except Exception as _error:
    RAGPipeline = None
    AI_IMPORT_ERROR = str(_error)


class StudyApp:
    def __init__(self, root: tk.Tk, settings: Optional[Settings] = None):
        self.root = root
        self.settings = settings or Settings.load()

        app_conf = self.settings.section("app")
        self.root.geometry(app_conf.get("window", "1280x860"))
        self.root.minsize(1080, 680)

        self.questions: List[Question] = []
        self.original_questions: List[Question] = []
        self.current_question_index = 0
        self.current_language = app_conf.get("language", "english")
        self.saved_language = self.current_language
        self.theme = app_conf.get("theme", "dark")
        self.user_answers: Dict[int, str] = {}
        self.performance = {"correct": 0, "incorrect": 0}
        self.answer_revealed = False
        self.selected_alternative = tk.StringVar()
        self.applied_translations: Dict[int, dict] = {}
        self.original_view: set[int] = set()
        self.ai_history: List[Dict[str, str]] = []
        self.ai_streaming = False
        self.ai_enabled = not AI_IMPORT_ERROR and bool(
            self.settings.get("model.enabled", True)
        )
        self.ai_queue: "queue.Queue" = queue.Queue()
        self.ai_worker: Optional[AIWorker] = None
        self.pipeline = None
        self.translations: Optional[TranslationService] = None
        self._translation_seq = 0
        self.ai_panel_visible = True

        self.store = QuestionStore(self.settings)

        if not self._load_questions():
            return

        self._restore_state()
        self._init_ai()

        translation_client = self.pipeline.client if self.pipeline is not None else None
        if translation_client is None and self.settings.get("model.enabled", True):
            try:
                from ai.ollama_client import OllamaClient

                translation_client = OllamaClient(
                    base_url=str(
                        self.settings.get("model.base_url", "http://127.0.0.1:11434")
                    ),
                    chat_model=str(
                        self.settings.get("model.chat_model", "qwen2.5:3b-instruct")
                    ),
                    timeout=int(self.settings.get("model.request_timeout", 180)),
                )
            except Exception:
                translation_client = None

        self.translations = TranslationService(
            self.settings,
            client=translation_client,
            retriever=self.pipeline,
        )

        ctk.set_appearance_mode(self.theme)
        ctk.set_default_color_theme("blue")

        self._build_menu()
        self._build_widgets()
        self._bind_keys()
        self.apply_language()
        self.show_question()
        self.calculate_performance_from_backup()
        self._poll_ai_queue()

    def t(self, key: str, **kwargs: Any) -> str:
        return translate(self.current_language, key, **kwargs)

    def _load_questions(self) -> bool:
        try:
            self.questions = self.store.load()
            self.original_questions = list(self.store.questions)
            return True
        except (FileNotFoundError, ValueError) as error:
            message = str(error) or f"Nenhuma questão encontrada em {self.store.questions_path}"
            messagebox.showerror(self.t("error"), message)
            return False

    def _init_ai(self) -> None:
        if not self.ai_enabled:
            if AI_IMPORT_ERROR:
                print(f"[ai] camada de IA indisponível: {AI_IMPORT_ERROR}")
            return
        try:
            self.pipeline = RAGPipeline(self.settings)
            self.ai_worker = AIWorker(self.pipeline, self.ai_queue)
        except Exception as error:
            print(f"[ai] falha ao inicializar pipeline: {error}")
            self.pipeline = None
            self.ai_worker = None

    def _restore_state(self) -> None:
        theme, answers, performance, language = self.store.load_backup()
        if theme in ("dark", "light"):
            self.theme = theme
        if language in ("english", "portuguese"):
            self.current_language = language
            self.saved_language = language
        self.user_answers = answers
        self.performance = performance
        self.store.apply_backup(self._read_backup_payload())

    def _read_backup_payload(self) -> dict:
        import json

        path = self.store.backup_path
        if not path.exists():
            return {}
        try:
            with open(path, "r", encoding="utf-8") as handle:
                return json.load(handle)
        except (OSError, ValueError):
            return {}

    def answer_language(self) -> str:
        if self.pipeline is not None:
            configured = self.settings.get("model.response_language", "auto")
            if configured in ("pt", "en"):
                return configured
        return "pt" if self.current_language == "portuguese" else "en"

    def _target_language(self) -> str:
        return "pt" if self.current_language == "portuguese" else "en"

    def _build_menu(self):
        self.menubar = tk.Menu(self.root, tearoff=0)

        self.menu_file = tk.Menu(self.menubar, tearoff=0)
        self.menu_file.add_command(label="Backup", command=self.manual_backup)
        self.menu_file.add_command(label="Sair", command=self.root.destroy)
        self.menubar.add_cascade(label="Arquivo", menu=self.menu_file)

        self.menu_study = tk.Menu(self.menubar, tearoff=0)
        self.menu_study.add_command(label="Buscar", command=lambda: open_search(self))
        self.menu_study.add_command(label="Stats", command=lambda: open_stats(self))
        self.menu_study.add_command(
            label="Unanswered", command=lambda: open_unanswered(self)
        )
        self.menubar.add_cascade(label="Estudo", menu=self.menu_study)

        self.menu_edit = tk.Menu(self.menubar, tearoff=0)
        self.menu_edit.add_command(label="Gabarito", command=lambda: edit_answer(self))
        self.menu_edit.add_command(
            label="Explicação", command=lambda: edit_explanation(self)
        )
        self.menubar.add_cascade(label="Editar", menu=self.menu_edit)

        self.menu_theme = tk.Menu(self.menubar, tearoff=0)
        self.menu_theme.add_command(label="Claro", command=self._set_light)
        self.menu_theme.add_command(label="Escuro", command=self._set_dark)
        self.menubar.add_cascade(label="Tema", menu=self.menu_theme)

        self.menu_lang = tk.Menu(self.menubar, tearoff=0)
        self.menu_lang.add_command(label="English", command=self._set_english)
        self.menu_lang.add_command(label="Português", command=self._set_portuguese)
        self.menubar.add_cascade(label="Idioma", menu=self.menu_lang)

        self.menu_ai = tk.Menu(self.menubar, tearoff=0)
        self.menu_ai.add_command(label=self.t("m_ai_toggle"), command=self.toggle_ai)
        self.menu_ai.add_command(
            label=self.t("m_ai_settings"), command=lambda: open_ai_settings(self)
        )
        self.menu_ai.add_command(
            label=self.t("m_ai_help"), command=lambda: open_ai_help(self)
        )
        self.menu_ai.add_command(
            label=self.t("m_ai_reprocess"), command=self.rebuild_question_cache
        )
        self.menu_ai.add_command(
            label=self.t("m_ai_ingest"), command=lambda: manual_ingest(self)
        )
        self.menu_ai.add_command(
            label=self.t("m_precompute_translations"),
            command=self.precompute_translations,
        )
        self.menubar.add_cascade(label=self.t("menu_ai"), menu=self.menu_ai)

        self.root.config(menu=self.menubar)

    def _build_widgets(self):
        main = ctk.CTkFrame(self.root, corner_radius=0)
        main.pack(fill="both", expand=True, padx=18, pady=12)

        header = ctk.CTkFrame(main, fg_color="transparent", corner_radius=0)
        header.pack(fill="x", pady=(0, 12))

        self.counter_label = ctk.CTkLabel(
            header,
            text="",
            font=ctk.CTkFont(family=FONT, size=14, weight="bold"),
        )
        self.counter_label.pack(side="left")

        progress_wrap = ctk.CTkFrame(header, fg_color="transparent", corner_radius=0)
        progress_wrap.pack(side="left", expand=True, fill="x", padx=24)
        self.progressbar = ctk.CTkProgressBar(progress_wrap, height=10)
        self.progressbar.pack(fill="x", pady=4)
        self.progressbar.set(0)

        self.score_label = ctk.CTkLabel(
            header,
            text="",
            font=ctk.CTkFont(family=FONT, size=11),
            text_color="gray60",
        )
        self.score_label.pack(side="left")

        self.ai_toggle_btn = ctk.CTkButton(
            header,
            text="",
            command=self.toggle_ai_panel,
            width=110,
            height=30,
            fg_color="transparent",
            border_width=1,
            text_color=("gray20", "gray80"),
            border_color=("gray60", "gray40"),
        )
        self.ai_toggle_btn.pack(side="left", padx=(16, 0))

        self.lang_btn = ctk.CTkButton(
            header,
            text="",
            command=self.toggle_language,
            width=100,
            height=30,
            fg_color="transparent",
            border_width=1,
            text_color=("gray20", "gray80"),
            border_color=("gray60", "gray40"),
        )
        self.lang_btn.pack(side="left", padx=(8, 0))

        self.theme_btn = ctk.CTkButton(
            header,
            text="",
            command=self.toggle_theme,
            width=110,
            height=30,
            fg_color="transparent",
            border_width=1,
            text_color=("gray20", "gray80"),
            border_color=("gray60", "gray40"),
        )
        self.theme_btn.pack(side="left", padx=(8, 0))

        body = ctk.CTkFrame(main, fg_color="transparent", corner_radius=0)
        body.pack(fill="both", expand=True)

        self.ai_panel = AIChatPanel(
            body,
            self.t,
            on_task=self.ask_ai,
            on_send=self.send_ai_question,
            on_clear=self.clear_ai_chat,
        )
        self.ai_panel.configure(width=400)
        self.ai_panel.pack_propagate(False)
        self.ai_panel.pack(side="right", fill="y", padx=(14, 0))

        self.left_frame = ctk.CTkFrame(body, fg_color="transparent", corner_radius=0)
        self.left_frame.pack(side="left", fill="both", expand=True)

        self.question_card = QuestionCard(
            self.left_frame,
            self.t,
            on_select=self.select_alternative,
            on_translate=self.force_translate,
            on_revert=self.revert_original,
        )
        self.question_card.pack(fill="x")

        footer = ctk.CTkFrame(self.left_frame, fg_color="transparent", corner_radius=0)
        footer.pack(side="bottom", fill="x", pady=(12, 0))

        self.clear_btn = ctk.CTkButton(
            footer,
            text="",
            command=self.clear_selection,
            width=140,
            fg_color="transparent",
            border_width=1,
            text_color=("gray20", "gray80"),
            border_color=("gray60", "gray40"),
        )
        self.clear_btn.pack(side="left")

        footer_spacer = ctk.CTkFrame(footer, fg_color="transparent", corner_radius=0)
        footer_spacer.pack(side="left", expand=True)

        self.reveal_btn = ctk.CTkButton(
            footer,
            text="",
            command=self.toggle_answer,
            width=170,
            height=38,
            font=ctk.CTkFont(family=FONT, size=12, weight="bold"),
        )
        self.reveal_btn.pack(side="left")

        footer_spacer_right = ctk.CTkFrame(footer, fg_color="transparent", corner_radius=0)
        footer_spacer_right.pack(side="left", expand=True)

        self.prev_btn = ctk.CTkButton(
            footer, text="", command=self.previous_question, width=110
        )
        self.prev_btn.pack(side="left", padx=(0, 6))

        self.next_btn = ctk.CTkButton(
            footer, text="", command=self.next_question, width=110
        )
        self.next_btn.pack(side="left")

        self.answer_panel = AnswerPanel(
            self.left_frame,
            self.t,
            tab_names=(self.t("tab_explanation"), self.t("tab_details")),
        )
        self.detail_labels = self.answer_panel.details.labels

    def _bind_keys(self):
        for letter in "abcd":
            self.root.bind(letter, self._on_letter_key)
            self.root.bind(letter.upper(), self._on_letter_key)
        self.root.bind("<Return>", lambda _event: self.toggle_answer())
        self.root.bind("<KP_Enter>", lambda _event: self.toggle_answer())
        self.root.bind("<Left>", lambda _event: self.previous_question())
        self.root.bind("<Right>", lambda _event: self.next_question())
        self.root.bind("<Control-l>", lambda _event: self._focus_ai_entry())
        self.root.bind("<Control-L>", lambda _event: self._focus_ai_entry())

    def _on_letter_key(self, event):
        widget = self.root.focus_get()
        if isinstance(widget, (tk.Entry, ctk.CTkEntry, tk.Text, ctk.CTkTextbox)):
            return
        self.select_alternative(event.char.upper())

    def _focus_ai_entry(self):
        if not self.ai_panel_visible:
            self.toggle_ai_panel()
        self.ai_panel.focus_input()

    def toggle_ai_panel(self):
        if self.ai_panel_visible:
            self.ai_panel.pack_forget()
            self.ai_panel_visible = False
        else:
            self.ai_panel.pack(
                side="right", fill="y", padx=(14, 0), before=self.left_frame
            )
            self.ai_panel_visible = True
        self._update_ai_toggle_btn()

    def apply_language(self):
        self.root.title(self.t("title"))
        self.question_card.update_language(self.t)
        self.answer_panel.update_language(self.t)
        self.ai_panel.update_language(self.t)
        self.answer_panel.set_tab_names((self.t("tab_explanation"), self.t("tab_details")))
        self.lang_btn.configure(text=self.t("lang_btn"))
        self._update_theme_btn()
        self._update_ai_toggle_btn()
        self.clear_btn.configure(text=self.t("clear"))
        self.prev_btn.configure(text=self.t("prev"))
        self.next_btn.configure(text=self.t("next"))
        self.reveal_btn.configure(
            text=self.t("hide_answer") if self.answer_revealed else self.t("show_answer")
        )

        self.menu_file.entryconfig(0, label=self.t("m_backup"))
        self.menu_file.entryconfig(1, label=self.t("m_exit"))
        self.menu_study.entryconfig(0, label=self.t("m_search"))
        self.menu_study.entryconfig(1, label=self.t("m_stats"))
        self.menu_study.entryconfig(2, label=self.t("m_unanswered"))
        self.menu_edit.entryconfig(0, label=self.t("m_edit_answer"))
        self.menu_edit.entryconfig(1, label=self.t("m_edit_explanation"))
        self.menu_theme.entryconfig(0, label=self.t("m_light"))
        self.menu_theme.entryconfig(1, label=self.t("m_dark"))
        self.menu_lang.entryconfig(0, label="English")
        self.menu_lang.entryconfig(1, label="Português")
        for index, key in enumerate(
            ("menu_file", "menu_study", "menu_edit", "menu_theme",
             "menu_lang", "menu_ai")
        ):
            self.menubar.entryconfig(index, label=self.t(key))
        self.menu_ai.entryconfig(0, label=self.t("m_ai_toggle"))
        self.menu_ai.entryconfig(1, label=self.t("m_ai_settings"))
        self.menu_ai.entryconfig(2, label=self.t("m_ai_help"))
        self.menu_ai.entryconfig(3, label=self.t("m_ai_reprocess"))
        self.menu_ai.entryconfig(4, label=self.t("m_ai_ingest"))
        self.menu_ai.entryconfig(5, label=self.t("m_precompute_translations"))

        self._refresh_ai_status()
        self.update_performance_display()
        self.show_question()
        self._refresh_details_tab()

    def _update_theme_btn(self):
        if self.theme == "dark":
            text = "Light mode" if self.current_language == "english" else "Modo claro"
        else:
            text = "Dark mode" if self.current_language == "english" else "Modo escuro"
        self.theme_btn.configure(text=text)

    def _update_ai_toggle_btn(self):
        self.ai_toggle_btn.configure(
            text=self.t("ai_hide") if self.ai_panel_visible else self.t("ai_show")
        )

    def toggle_language(self):
        self.current_language = (
            "portuguese" if self.current_language == "english" else "english"
        )
        self.apply_language()

    def toggle_theme(self):
        self.theme = "light" if self.theme == "dark" else "dark"
        ctk.set_appearance_mode(self.theme)
        self._update_theme_btn()
        self.save_backup()

    def _set_light(self):
        if self.theme != "light":
            self.toggle_theme()

    def _set_dark(self):
        if self.theme != "dark":
            self.toggle_theme()

    def _set_english(self):
        if self.current_language != "english":
            self.toggle_language()

    def _set_portuguese(self):
        if self.current_language != "portuguese":
            self.toggle_language()

    def ensure_backup_dir(self):
        self.store.backup_path.parent.mkdir(parents=True, exist_ok=True)

    def save_backup(self):
        self.store.save_backup(
            self.user_answers,
            self.performance,
            self.theme,
            language=self.current_language,
        )

    def manual_backup(self):
        self.save_backup()
        messagebox.showinfo(self.t("backup_title"), self.t("backup_saved"))

    def calculate_performance_from_backup(self):
        try:
            performance, _ = self.store.recompute_performance(self.user_answers)
            self.performance = performance
            self.update_performance_display()
        except Exception as error:
            print(f"[app] erro ao calcular desempenho: {error}")

    def select_alternative(self, letter: str):
        if not self.questions:
            return
        index = self.current_question_index
        question = self.questions[index]

        if letter not in question.alternatives:
            return

        previous = self.user_answers.get(index)
        if previous == letter:
            return

        if question.checked:
            if previous is not None:
                if previous == question.correct_answer:
                    self.performance["correct"] -= 1
                else:
                    self.performance["incorrect"] -= 1
            question.checked = False
            question.was_correct = None

        self.user_answers[index] = letter
        is_correct = letter == question.correct_answer

        if not question.checked:
            if is_correct:
                self.performance["correct"] += 1
            else:
                self.performance["incorrect"] += 1
            question.checked = True
            question.was_correct = is_correct

        self.selected_alternative.set(letter)
        self.question_card.set_selected(letter)
        self.question_card.apply_reveal(self.answer_revealed, question.correct_answer)
        self.update_performance_display()
        if self.answer_revealed:
            self._render_answer()
            self._refresh_details_tab()
        self.save_backup()

    def clear_selection(self):
        if not self.questions:
            return
        self.selected_alternative.set("")
        index = self.current_question_index

        if index in self.user_answers:
            question = self.questions[index]
            if question.checked:
                if question.was_correct:
                    self.performance["correct"] -= 1
                else:
                    self.performance["incorrect"] -= 1
                question.checked = False
                question.was_correct = None
            del self.user_answers[index]

        self.hide_answer()
        self.question_card.set_selected("")
        self.question_card.apply_reveal(False, None)
        self.update_performance_display()
        self.save_backup()

    def toggle_answer(self):
        if not self.questions:
            return
        if self.answer_revealed:
            self.hide_answer()
        else:
            self.reveal_answer()

    def reveal_answer(self):
        if not self.questions:
            return
        self.answer_revealed = True
        self.answer_panel.pack(fill="both", expand=True, pady=(12, 0))
        self.reveal_btn.configure(text=self.t("hide_answer"))
        question = self.questions[self.current_question_index]
        self.question_card.apply_reveal(True, question.correct_answer)
        self._render_answer()

    def hide_answer(self):
        self.answer_revealed = False
        self.answer_panel.pack_forget()
        self.reveal_btn.configure(text=self.t("show_answer"))
        self.question_card.apply_reveal(False, None)

    def _render_answer(self):
        if not self.questions:
            return

        index = self.current_question_index
        question = self.questions[index]
        user_answer = self.user_answers.get(index)

        if not question.has_answer or question.correct_answer is None:
            self.answer_panel.set_verdict(self.t("no_answer"), "gray60")
            self.answer_panel.set_line("")
            self.answer_panel.set_explanation("")
            return

        correct = question.correct_answer

        if user_answer is None:
            self.answer_panel.set_verdict(self.t("unanswered"), "gray60")
            self.answer_panel.set_line(self.t("correct_answer", a=correct))
        elif user_answer == correct:
            self.answer_panel.set_verdict("✓  " + self.t("correct"), "#22c55e")
            self.answer_panel.set_line(self.t("your_answer", a=user_answer))
        else:
            self.answer_panel.set_verdict("✗  " + self.t("wrong"), "#ef4444")
            self.answer_panel.set_line(
                f"{self.t('your_answer', a=user_answer)}    ·    "
                f"{self.t('correct_answer', a=correct)}"
            )

        explanation = question.explanation or ""
        payload = self._applied_payload(index)
        if self._target_language() == "en" and payload:
            explanation = payload.get("explanation") or explanation
        self.answer_panel.set_explanation(explanation)

    def show_question(self):
        if not self.questions:
            return

        question = self.questions[self.current_question_index]
        self.hide_answer()

        self.counter_label.configure(
            text=self.t(
                "question_of",
                i=self.current_question_index + 1,
                n=len(self.questions),
            )
            + f"  ·  {question.level} · {question.track}"
        )

        if self.current_question_index in self.user_answers:
            self.selected_alternative.set(self.user_answers[self.current_question_index])
        else:
            self.selected_alternative.set("")

        self._apply_question_display()
        self.question_card.set_selected(self.selected_alternative.get())
        self.question_card.apply_reveal(False, None)
        self.clear_ai_chat()
        self._refresh_details_tab()
        self._maybe_auto_translate()

    def _applied_payload(self, index: int) -> Optional[dict]:
        if index in self.original_view:
            return None
        payload = self.applied_translations.get(index)
        if payload and payload.get("target") == self._target_language():
            return payload
        return None

    def _apply_question_display(self):
        if not self.questions:
            return
        index = self.current_question_index
        question = self.questions[index]
        payload = self._applied_payload(index)

        if payload:
            statement = payload.get("statement") or question.text_en
            alternatives = {
                letter: alt.text for letter, alt in question.alternatives.items()
            }
            translated = payload.get("alternatives") or {}
            for letter, text in translated.items():
                if letter in alternatives:
                    alternatives[letter] = text
            provider = payload.get("provider", "google")
            key = (
                "translation_done_local" if provider == "local" else "translation_done_google"
            )
            self.question_card.set_translation_status(self.t(key), False)
            self.question_card.set_revert_enabled(True)
        else:
            statement = question.text_en
            alternatives = {
                letter: alt.text for letter, alt in question.alternatives.items()
            }
            self.question_card.set_translation_status("", False)
            self.question_card.set_revert_enabled(False)

        self.question_card.set_statement(statement)
        self.question_card.set_alternatives(alternatives)

    def preview_text(self, index: int) -> str:
        if not self.questions:
            return ""
        question = self.questions[index]
        payload = self._applied_payload(index)
        if payload and payload.get("statement"):
            return payload["statement"]
        return question.text_en

    def _maybe_auto_translate(self):
        if not self.questions or self.translations is None:
            return
        if not self.settings.get("translation.auto", True):
            return
        index = self.current_question_index
        question = self.questions[index]
        target = self._target_language()
        if target != "pt" and not question.explanation:
            return
        if index in self.applied_translations or index in self.original_view:
            return
        self._start_translation(index, question, target, force=False)

    def _start_translation(self, index: int, question: Question, target: str, force: bool):
        if self.translations is None:
            return
        self._translation_seq += 1
        seq = self._translation_seq
        self.question_card.set_translation_status(self.t("translating"), True)

        def done(payload: dict):
            self.ai_queue.put(
                ("translation", {"type": "translation_done", "seq": seq,
                                 "index": index, "payload": payload})
            )

        def fail(error: Exception):
            self.ai_queue.put(
                ("translation", {"type": "translation_error", "seq": seq,
                                 "error": str(error)})
            )

        self.translations.translate_async(
            question, target, done, fail, force=force
        )

    def _translation_done(self, seq: int, index: int, payload: dict):
        if seq != self._translation_seq:
            return
        self.applied_translations[index] = payload
        if index == self.current_question_index:
            self._apply_question_display()
            if self.answer_revealed:
                self._render_answer()

    def _translation_failed(self, seq: int, error: str):
        if seq != self._translation_seq:
            return
        self.question_card.set_translation_status(self.t("translation_failed"), False)
        print(f"[traducao] {error}")

    def force_translate(self):
        if not self.questions or self.translations is None:
            return
        index = self.current_question_index
        self.original_view.discard(index)
        self._start_translation(
            index, self.questions[index], self._target_language(), force=True
        )

    def revert_original(self):
        if not self.questions:
            return
        index = self.current_question_index
        self.original_view.add(index)
        self._apply_question_display()
        if self.answer_revealed:
            self._render_answer()

    def update_performance_display(self):
        correct = self.performance["correct"]
        incorrect = self.performance["incorrect"]
        total = correct + incorrect
        score = (correct / total * 100) if total else 0
        self.score_label.configure(
            text=self.t("score", c=correct, w=incorrect, p=f"{score:.1f}")
        )

        answered = len([i for i in self.user_answers if i < len(self.questions)])
        total_q = len(self.questions) or 1
        self.progressbar.set(answered / total_q)

    def next_question(self):
        if self.current_question_index < len(self.questions) - 1:
            self.current_question_index += 1
            self.show_question()

    def previous_question(self):
        if self.current_question_index > 0:
            self.current_question_index -= 1
            self.show_question()

    def jump_to_question(self, index: int):
        self.current_question_index = index
        self.show_question()

    def find_question_indices(self, term: str):
        found = []
        for index, question in enumerate(self.questions):
            if term in question.text_en.lower():
                found.append(index)
                continue
            payload = self.applied_translations.get(index)
            if payload:
                statement = str(payload.get("statement", "")).lower()
                if term in statement:
                    found.append(index)
                    continue
                if any(term in str(v).lower() for v in payload.get("alternatives", {}).values()):
                    found.append(index)
                    continue
            if any(term in alt.text.lower() for alt in question.alternatives.values()):
                found.append(index)
        return found

    def update_correct_answer(self, new_answer: str):
        if not self.questions:
            return
        index = self.current_question_index
        question = self.questions[index]
        old_answer = question.correct_answer
        question.correct_answer = new_answer
        question.has_answer = True

        if index in self.user_answers:
            user_answer = self.user_answers[index]
            was_correct = (user_answer == old_answer) if old_answer else False
            is_correct_now = user_answer == new_answer
            if question.checked:
                if was_correct and not is_correct_now:
                    self.performance["correct"] -= 1
                    self.performance["incorrect"] += 1
                elif not was_correct and is_correct_now:
                    self.performance["correct"] += 1
                    self.performance["incorrect"] -= 1
                question.was_correct = is_correct_now

        self.update_performance_display()
        self.save_backup()
        self.question_card.set_selected(self.selected_alternative.get())
        self.question_card.apply_reveal(self.answer_revealed, question.correct_answer)
        if self.answer_revealed:
            self._render_answer()
        self._refresh_details_tab()
        messagebox.showinfo(self.t("ok"), self.t("edit_answer_updated", a=new_answer))

    def update_explanation(self, text: str):
        if not self.questions:
            return
        question = self.questions[self.current_question_index]
        question.explanation = text
        self.applied_translations.pop(self.current_question_index, None)
        self.save_backup()
        if self.answer_revealed:
            self._render_answer()
        self._refresh_details_tab()
        messagebox.showinfo(self.t("ok"), self.t("edit_explanation_updated"))

    def sync_pipeline_settings(self):
        if self.pipeline is not None:
            self.pipeline.settings = self.settings
            self.pipeline.model_conf = self.settings.section("model")
            self.pipeline.rag_conf = self.settings.section("rag")
            self.pipeline.client.chat_model = self.settings.get("model.chat_model")
            self.pipeline.client.embedding_model = self.settings.get(
                "model.embedding_model"
            )
            self.pipeline.cache.enabled = bool(self.settings.get("cag.enabled"))
        self._refresh_ai_status()
        self._refresh_details_tab()

    def _ai_usable(self) -> bool:
        return (
            self.ai_enabled
            and self.pipeline is not None
            and self.pipeline.model_available()
        )

    def ai_status(self) -> str:
        if not self.ai_enabled or self.pipeline is None:
            return self.t("ai_offline")
        try:
            if not self.pipeline.model_available():
                return self.t("ai_offline")
        except Exception:
            return self.t("ai_offline")
        model = self.settings.get("model.chat_model", "")
        if self.pipeline.is_ready():
            stats = self.pipeline.store.stats()
            chunks = stats.get("chunks", 0)
            base = "conhecimento: %d chunks" % chunks
        else:
            base = self.t("ai_no_context")
        lang = self.answer_language().upper()
        return f"{model} · {lang} · {base}"

    def _refresh_ai_status(self):
        usable = self._ai_usable()
        self.ai_panel.set_status(self.ai_status(), "ok" if usable else "off")
        self._refresh_ai_buttons()

    def _refresh_ai_buttons(self):
        self.ai_panel.set_enabled(self._ai_usable())

    def toggle_ai(self):
        self.ai_enabled = not self.ai_enabled
        state = "on" if self.ai_enabled else "off"
        print(f"[ai] tutor {state}")
        self._refresh_ai_status()

    def ask_ai(self, task: str = "explain"):
        if not self._ai_usable() or self.ai_worker is None:
            self.ai_panel.set_message(self.t("ai_offline"))
            return
        if not self.questions:
            return
        question = self.questions[self.current_question_index]
        self.ai_panel.begin_stream()
        self.ai_panel.set_status(self.t("ai_thinking"), "busy")
        self.ai_streaming = True
        self._refresh_ai_buttons()
        self.ai_worker.ask(
            question,
            task=task,
            history=list(self.ai_history),
            language=self.answer_language(),
        )

    def send_ai_question(self):
        if not self._ai_usable() or self.ai_worker is None:
            self.ai_panel.set_message(self.t("ai_offline"))
            return
        message = self.ai_panel.take_input()
        if not message or not self.questions:
            return
        self.ai_panel.append_user(message)
        self.ai_panel.set_status(self.t("ai_generating"), "busy")
        self.ai_streaming = True
        self._refresh_ai_buttons()
        self.ai_worker.ask(
            self.questions[self.current_question_index],
            task="free",
            user_message=message,
            history=list(self.ai_history),
            language=self.answer_language(),
        )

    def clear_ai_chat(self):
        self.ai_history = []
        self.ai_panel.clear_history()
        self.ai_panel.set_status(self.ai_status(), "ok" if self._ai_usable() else "off")

    def _poll_ai_queue(self):
        try:
            while True:
                _, event = self.ai_queue.get_nowait()
                self._handle_ai_event(event)
        except queue.Empty:
            pass
        self.root.after(60, self._poll_ai_queue)

    def _handle_ai_event(self, event: dict):
        kind = event.get("type")
        if kind == "delta":
            self.ai_panel.stream_delta(event.get("text", ""))
        elif kind == "error":
            self.ai_streaming = False
            self._refresh_ai_buttons()
            self.ai_panel.set_status(
                self.t("ai_error", msg=event.get("text", "")), "off"
            )
        elif kind == "done":
            self.ai_streaming = False
            self._refresh_ai_buttons()
            self._render_ai_result(event)
            self._refresh_ai_status()
        elif kind == "finished":
            if self.ai_streaming:
                self.ai_streaming = False
                self._refresh_ai_buttons()
                self._refresh_ai_status()
        elif kind == "translation_done":
            self._translation_done(event.get("seq", -1), event.get("index", -1),
                                   event.get("payload") or {})
        elif kind == "translation_error":
            self._translation_failed(event.get("seq", -1),
                                     event.get("error", ""))
        elif kind == "precompute_done":
            self._precompute_done(event.get("count", 0), event.get("target", "pt"))

    def _render_ai_result(self, event: dict):
        text = event.get("text") or ""
        if not self.ai_panel.output.get("0.0", "end").strip():
            self.ai_panel.set_message(text)
        citations = event.get("citations") or []
        facts = event.get("graph_facts") or []

        self.ai_panel.set_sources([c.short_label() for c in citations])
        if facts:
            self.ai_panel.set_facts(facts)

        if text.strip():
            self.ai_history.append({"role": "assistant", "content": text})
            if len(self.ai_history) > 8:
                self.ai_history = self.ai_history[-8:]

    def precompute_translations(self):
        if self.translations is None or not self.questions:
            messagebox.showinfo(self.t("menu_ai"), self.t("ai_offline"))
            return
        limit = int(self.settings.get("translation.precompute_limit", 100))
        target = self._target_language()
        selected = list(self.questions[:limit])
        self.ai_panel.set_status(self.t("precompute_started"), "busy")

        def work():
            done = 0
            for question in selected:
                try:
                    self.translations.translate(question, target)
                    done += 1
                except Exception as error:
                    print(f"[traducao] {error}")
            self.ai_queue.put(
                ("translation", {"type": "precompute_done", "count": done,
                                 "target": target})
            )

        import threading

        threading.Thread(target=work, daemon=True).start()

    def _precompute_done(self, count: int, target: str):
        self.ai_panel.set_status(self.ai_status(), "ok" if self._ai_usable() else "off")
        self.applied_translations.clear()
        self.original_view.clear()
        self._apply_question_display()
        if self.answer_revealed:
            self._render_answer()
        messagebox.showinfo(
            self.t("menu_ai"), self.t("precompute_done", n=count)
        )

    def rebuild_question_cache(self):
        if not self.ai_enabled or self.pipeline is None:
            messagebox.showinfo(self.t("menu_ai"), self.t("ai_offline"))
            return
        if not self.pipeline.is_ready():
            messagebox.showinfo(
                self.t("menu_ai"),
                self.t("vectorstore_missing"),
            )
            return
        self.ai_panel.set_status(self.t("ingest_running"), "busy")

        def work():
            try:
                self.pipeline.question_cache.data = {}
                self.pipeline.precompute_questions(self.questions)
            except Exception as error:
                print(f"[ai] falha no cache: {error}")

        import threading

        threading.Thread(target=work, daemon=True).start()

    def test_ai_connection(self):
        if self.pipeline is None:
            return False, AI_IMPORT_ERROR
        try:
            ok = self.pipeline.model_available()
        except Exception:
            ok = False
        return ok, self.settings.get("model.chat_model", "")

    def _refresh_details_tab(self):
        if not self.questions:
            return
        question = self.questions[self.current_question_index]
        values = {
            "details_id": str(question.id),
            "details_level": question.level or "-",
            "details_track": question.track or "-",
            "details_answer": question.correct_answer or self.t("no_answer"),
            "details_weight": question.weight,
            "details_modified": (
                self.t("yes") if question != self._original_by_index()
                else self.t("no")
            ),
        }
        self.answer_panel.details.set_values(values)

        sources_lines: List[str] = []
        entities_lines: List[str] = []
        if self.pipeline is not None:
            try:
                retrieval = self.pipeline.retrieve(
                    question,
                    use_cache=bool(self.settings.get("cag.precompute_questions")),
                )
                for citation in retrieval.citations:
                    sources_lines.append(
                        f"{citation.label()}  (score {citation.score:.2f})"
                    )
                    sources_lines.append(f"    {citation.snippet[:180]}")
                for fact in retrieval.graph_facts:
                    entities_lines.append(f"- {fact}")
                if not entities_lines:
                    concepts = self.pipeline.graph.related_concepts(
                        retrieval.query, limit=8
                    )
                    entities_lines = [f"- {concept}" for concept in concepts]
            except Exception as error:
                sources_lines = [f"[erro] {error}"]
        else:
            sources_lines = [self.t("ai_offline")]

        self.answer_panel.details.set_sources(sources_lines)
        self.answer_panel.details.set_entities(entities_lines)

    def _original_by_index(self):
        index = self.current_question_index
        if 0 <= index < len(self.original_questions):
            return self.original_questions[index]
        return None


def main():
    settings = Settings.load()
    root = ctk.CTk()
    StudyApp(root, settings)
    root.mainloop()
