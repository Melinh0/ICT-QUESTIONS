#!/usr/bin/env python3
# -*- coding: utf-8 -*-

import queue
import threading
import tkinter as tk
from tkinter import messagebox, simpledialog
from typing import Any, Dict, List, Optional

import customtkinter as ctk

from core.config import Settings
from core.i18n import translate
from core.models import Question
from core.store import QuestionStore

try:
    from ai.rag import RAGPipeline

    AI_IMPORT_ERROR = ""
except Exception as _error:  # noqa: BLE001
    RAGPipeline = None  # type: ignore
    AI_IMPORT_ERROR = str(_error)

try:
    from deep_translator import GoogleTranslator
except Exception:  # noqa: BLE001
    GoogleTranslator = None

FONT = "Segoe UI"

COLORS = {
    "correct": ("#16a34a", "#22c55e"),
    "correct_bg": ("#dcfce7", "#102a1a"),
    "wrong": ("#dc2626", "#ef4444"),
    "wrong_bg": ("#fee2e2", "#2a1215"),
    "selected": ("#dbeafe", "#1e3a5f"),
    "selected_badge": ("#2563eb", "#3b82f6"),
    "muted": ("gray40", "gray60"),
    "default_row": ("gray92", "gray14"),
    "default_badge": ("gray80", "gray22"),
    "hover_row": ("gray95", "gray18"),
    "hover_badge": ("gray85", "gray25"),
    "chip": ("gray88", "gray20"),
    "ai_bg": ("gray96", "gray13"),
}

AI_QUICK_TASKS = (
    ("explain", "ai_quick_explain"),
    ("correct", "ai_quick_correct"),
    ("wrong", "ai_quick_wrong"),
    ("commands", "ai_quick_command"),
    ("example", "ai_quick_example"),
)


class AIWorker:
    def __init__(self, pipeline: Any, event_queue: "queue.Queue"):
        self.pipeline = pipeline
        self.queue = event_queue
        self.active = False

    def ask(
        self,
        question: Question,
        task: str = "explain",
        user_message: Optional[str] = None,
        history: Optional[List[Dict[str, str]]] = None,
        language: str = "pt",
    ) -> None:
        if self.active:
            return
        self.active = True
        thread = threading.Thread(
            target=self._run,
            args=(question, task, user_message, history, language),
            daemon=True,
        )
        thread.start()

    def _run(
        self,
        question: Question,
        task: str,
        user_message: Optional[str],
        history: Optional[List[Dict[str, str]]],
        language: str,
    ) -> None:
        try:
            stream = self.pipeline.answer(
                question,
                task=task,
                history=history or [],
                user_message=user_message,
                stream=True,
            )
            for event in stream:
                self.queue.put(("ai", event))
            self.queue.put(("ai", {"type": "finished"}))
        except Exception as error:  # noqa: BLE001
            self.queue.put(("ai", {"type": "error", "text": str(error)}))
        finally:
            self.active = False


class StudyApp:
    def __init__(self, root: tk.Tk, settings: Optional[Settings] = None):
        self.root = root
        self.settings = settings or Settings.load()

        app_conf = self.settings.section("app")
        self.root.title(translate("english", "title"))
        self.root.geometry(app_conf.get("window", "1180x860"))
        self.root.minsize(940, 680)

        self.questions: List[Question] = []
        self.original_questions: List[Question] = []
        self.current_question_index = 0
        self.current_language = app_conf.get("language", "english")
        self.theme = app_conf.get("theme", "dark")
        self.saved_language = self.current_language
        self.translated_questions: Dict[int, Dict[str, str]] = {}
        self.user_answers: Dict[int, str] = {}
        self.performance = {"correct": 0, "incorrect": 0}
        self.answer_revealed = False
        self.selected_alternative = tk.StringVar()
        self.search_var = tk.StringVar()
        self.ai_history: List[Dict[str, str]] = []
        self.ai_streaming = False
        self.ai_enabled = not AI_IMPORT_ERROR and bool(
            self.settings.get("model.enabled", True)
        )
        self.ai_queue: "queue.Queue" = queue.Queue()
        self.ai_worker: Optional[AIWorker] = None
        self.pipeline = None

        self.store = QuestionStore(self.settings)
        self.translator = None
        if GoogleTranslator is not None:
            provider = self.settings.get("translation.provider", "google")
            target = "en" if self.current_language == "english" else "pt"
            if provider == "google":
                self.translator = GoogleTranslator(source="auto", target=target)

        if not self._load_questions():
            return

        self._restore_state()

        self._init_ai()

        ctk.set_appearance_mode(self.theme)
        ctk.set_default_color_theme("blue")

        self._build_menu()
        self._build_widgets()
        self._bind_keys()
        self.apply_language()
        self.show_question()
        self.calculate_performance_from_backup()
        self._poll_ai_queue()

    # ------------------------------------------------------------------
    # Dados
    # ------------------------------------------------------------------
    def _load_questions(self) -> bool:
        try:
            self.questions = self.store.load()
            self.original_questions = list(self.store.questions)
            print(f"Carregadas {len(self.questions)} questões")
            return True
        except (FileNotFoundError, ValueError) as error:
            if error.args and str(error):
                messagebox.showerror("Erro", str(error))
            else:
                messagebox.showerror(
                    "Erro", f"Nenhuma questão encontrada em {self.store.questions_path}"
                )
            return False

    def _init_ai(self) -> None:
        if not self.ai_enabled:
            if AI_IMPORT_ERROR:
                print(f"[ai] camada de IA indisponível: {AI_IMPORT_ERROR}")
            return
        try:
            self.pipeline = RAGPipeline(self.settings)
            self.ai_worker = AIWorker(self.pipeline, self.ai_queue)
        except Exception as error:  # noqa: BLE001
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

    # ------------------------------------------------------------------
    # i18n
    # ------------------------------------------------------------------
    def t(self, key: str, **kwargs: Any) -> str:
        return translate(self.current_language, key, **kwargs)

    def answer_language(self) -> str:
        if self.pipeline is not None:
            configured = self.settings.get("model.response_language", "auto")
            if configured in ("pt", "en"):
                return configured
        return "pt" if self.current_language == "portuguese" else "en"

    def apply_language(self):
        self.root.title(self.t("title"))
        self.section_question.configure(text=self.t("statement"))
        self.section_alternatives.configure(text=self.t("alternatives"))
        self.section_answer.configure(text=self.t("explanation"))
        self.section_ai.configure(text=self.t("ai_title"))
        self.section_details.configure(text=self.t("details_title"))
        self.lang_btn.configure(text=self.t("lang_btn"))
        self._update_theme_btn()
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
        self.menu_ai.entryconfig(0, label=self.t("m_ai_toggle"))
        self.menu_ai.entryconfig(1, label=self.t("m_ai_settings"))
        self.menu_ai.entryconfig(2, label=self.t("m_ai_reprocess"))
        self.menu_ai.entryconfig(3, label=self.t("m_ai_ingest"))

        self.ai_ask_btn.configure(text=self.t("ai_send"))
        self.ai_clear_btn.configure(text=self.t("ai_clear_chat"))
        self.ai_status_label.configure(text=self.ai_status())
        self._refresh_ai_buttons()

        self.update_performance_display()
        self.show_question()
        self._refresh_details_tab()

    def _update_theme_btn(self):
        if self.theme == "dark":
            text = "Light mode" if self.current_language == "english" else "Modo claro"
        else:
            text = "Dark mode" if self.current_language == "english" else "Modo escuro"
        self.theme_btn.configure(text=text)

    def toggle_language(self):
        self.current_language = (
            "portuguese" if self.current_language == "english" else "english"
        )
        if self.translator is None and GoogleTranslator is not None:
            if self.settings.get("translation.provider", "google") == "google":
                target = "en" if self.current_language == "english" else "pt"
                self.translator = GoogleTranslator(source="auto", target=target)
        elif self.translator is not None:
            target = "en" if self.current_language == "english" else "pt"
            self.translator = GoogleTranslator(source="auto", target=target)
        self.apply_language()

    def toggle_theme(self):
        self.theme = "light" if self.theme == "dark" else "dark"
        ctk.set_appearance_mode(self.theme)
        self._update_theme_btn()
        self.save_backup()

    # ------------------------------------------------------------------
    # Backup
    # ------------------------------------------------------------------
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
        messagebox.showinfo("Backup", self.t("backup_saved"))

    def calculate_performance_from_backup(self):
        try:
            performance, _ = self.store.recompute_performance(self.user_answers)
            self.performance = performance
            self.update_performance_display()
        except Exception as error:  # noqa: BLE001
            print(f"Erro ao calcular desempenho: {error}")

    # ------------------------------------------------------------------
    # Menu
    # ------------------------------------------------------------------
    def _build_menu(self):
        self.menubar = tk.Menu(self.root)

        self.menu_file = tk.Menu(self.menubar, tearoff=0)
        self.menu_file.add_command(label="Salvar backup agora", command=self.manual_backup)
        self.menu_file.add_command(label="Sair", command=self.root.destroy)
        self.menubar.add_cascade(label="Arquivo", menu=self.menu_file)

        self.menu_study = tk.Menu(self.menubar, tearoff=0)
        self.menu_study.add_command(label="Buscar questões…", command=self.open_search_dialog)
        self.menu_study.add_command(label="Estatísticas", command=self.show_statistics)
        self.menu_study.add_command(
            label="Questões não respondidas", command=self.show_unanswered_questions
        )
        self.menubar.add_cascade(label="Estudo", menu=self.menu_study)

        self.menu_edit = tk.Menu(self.menubar, tearoff=0)
        self.menu_edit.add_command(label="Editar gabarito", command=self.edit_correct_answer)
        self.menu_edit.add_command(label="Editar explicação", command=self.edit_explanation)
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
        self.menu_ai.add_command(label=self.t("m_ai_settings"), command=self.open_ai_settings)
        self.menu_ai.add_command(
            label=self.t("m_ai_reprocess"), command=self.rebuild_question_cache
        )
        self.menu_ai.add_command(
            label=self.t("m_ai_ingest"), command=self.rebuild_knowledge_base
        )
        self.menubar.add_cascade(label=self.t("menu_ai"), menu=self.menu_ai)

        self.root.config(menu=self.menubar)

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

    # ------------------------------------------------------------------
    # Interface
    # ------------------------------------------------------------------
    def _build_widgets(self):
        main = ctk.CTkFrame(self.root, corner_radius=0)
        main.pack(fill="both", expand=True, padx=24, pady=24)

        header = ctk.CTkFrame(main, fg_color="transparent", corner_radius=0)
        header.pack(fill="x", pady=(0, 16))

        self.counter_label = ctk.CTkLabel(
            header, text="",
            font=ctk.CTkFont(family=FONT, size=14, weight="bold")
        )
        self.counter_label.pack(side="left")

        progress_wrap = ctk.CTkFrame(header, fg_color="transparent", corner_radius=0)
        progress_wrap.pack(side="left", expand=True, fill="x", padx=24)
        self.progressbar = ctk.CTkProgressBar(progress_wrap, height=10)
        self.progressbar.pack(fill="x", pady=4)
        self.progressbar.set(0)

        self.score_label = ctk.CTkLabel(
            header, text="",
            font=ctk.CTkFont(family=FONT, size=11),
            text_color=COLORS["muted"]
        )
        self.score_label.pack(side="left")

        self.lang_btn = ctk.CTkButton(
            header, text="Português", command=self.toggle_language,
            width=100, fg_color="transparent", border_width=1,
            text_color=("gray20", "gray80"),
            border_color=("gray60", "gray40")
        )
        self.lang_btn.pack(side="left", padx=(16, 4))

        self.theme_btn = ctk.CTkButton(
            header, text="Modo claro", command=self.toggle_theme,
            width=100, fg_color="transparent", border_width=1,
            text_color=("gray20", "gray80"),
            border_color=("gray60", "gray40")
        )
        self.theme_btn.pack(side="left")

        qcard = ctk.CTkFrame(main, corner_radius=12)
        qcard.pack(fill="both", expand=True, pady=(0, 14))

        self.section_question = ctk.CTkLabel(
            qcard, text="ENUNCIADO",
            font=ctk.CTkFont(family=FONT, size=9, weight="bold"),
            text_color=COLORS["muted"]
        )
        self.section_question.pack(anchor="w", padx=24, pady=(18, 8))

        question_inner = ctk.CTkFrame(qcard, fg_color="transparent", corner_radius=0)
        question_inner.pack(fill="both", expand=True, padx=24, pady=(0, 20))

        self.question_text = ctk.CTkTextbox(
            question_inner, font=ctk.CTkFont(family=FONT, size=13),
            wrap="word", border_width=0, corner_radius=0
        )
        self.question_text.pack(side="left", fill="both", expand=True)

        q_scroll = ctk.CTkScrollbar(
            question_inner, command=self.question_text._textbox.yview
        )
        q_scroll.pack(side="right", fill="y")
        self.question_text._textbox.configure(yscrollcommand=q_scroll.set)
        self.question_text.configure(state="disabled")

        acard = ctk.CTkFrame(main, corner_radius=12)
        acard.pack(fill="x", pady=(0, 14))

        self.section_alternatives = ctk.CTkLabel(
            acard, text="ALTERNATIVAS",
            font=ctk.CTkFont(family=FONT, size=9, weight="bold"),
            text_color=COLORS["muted"]
        )
        self.section_alternatives.pack(anchor="w", padx=18, pady=(16, 10))

        self.alt_rows = []
        for i in range(4):
            self.alt_rows.append(self._create_alternative_row(acard, i))

        self.answer_panel = ctk.CTkFrame(main, corner_radius=12)
        self.tabview = ctk.CTkTabview(self.answer_panel, corner_radius=8)
        self.tabview.pack(fill="both", expand=True, padx=8, pady=8)

        self.tab_explanation = self.tabview.add("Explicação")
        self.tab_ai = self.tabview.add("Tutor IA")
        self.tab_details = self.tabview.add("Detalhes")

        self._build_explanation_tab()
        self._build_ai_tab()
        self._build_details_tab()

        footer = ctk.CTkFrame(main, fg_color="transparent", corner_radius=0)
        footer.pack(fill="x", pady=(16, 0))

        self.clear_btn = ctk.CTkButton(
            footer, text="Limpar seleção", command=self.clear_selection,
            width=130, fg_color="transparent", border_width=1,
            text_color=("gray20", "gray80"),
            border_color=("gray60", "gray40")
        )
        self.clear_btn.pack(side="left")

        footer_spacer_left = ctk.CTkFrame(footer, fg_color="transparent", corner_radius=0)
        footer_spacer_left.pack(side="left", expand=True)

        self.reveal_btn = ctk.CTkButton(
            footer, text="Revelar resposta", command=self.toggle_answer,
            width=170, height=38,
            font=ctk.CTkFont(family=FONT, size=12, weight="bold")
        )
        self.reveal_btn.pack(side="left")

        footer_spacer_right = ctk.CTkFrame(footer, fg_color="transparent", corner_radius=0)
        footer_spacer_right.pack(side="left", expand=True)

        nav = ctk.CTkFrame(footer, fg_color="transparent", corner_radius=0)
        nav.pack(side="right")

        self.prev_btn = ctk.CTkButton(
            nav, text="← Anterior", command=self.previous_question, width=110
        )
        self.prev_btn.pack(side="left", padx=(0, 6))

        self.next_btn = ctk.CTkButton(
            nav, text="Próxima →", command=self.next_question, width=110
        )
        self.next_btn.pack(side="right")

    def _build_explanation_tab(self):
        parent = self.tab_explanation

        self.verdict_label = ctk.CTkLabel(
            parent, text="",
            font=ctk.CTkFont(family=FONT, size=15, weight="bold")
        )
        self.verdict_label.pack(anchor="w", padx=18, pady=(14, 4))

        self.answer_line = ctk.CTkLabel(
            parent, text="", font=ctk.CTkFont(family=FONT, size=11)
        )
        self.answer_line.pack(anchor="w", padx=18, pady=(0, 10))

        self.section_answer = ctk.CTkLabel(
            parent, text="EXPLICAÇÃO",
            font=ctk.CTkFont(family=FONT, size=9, weight="bold"),
            text_color=COLORS["muted"]
        )
        self.section_answer.pack(anchor="w", padx=18, pady=(0, 6))

        answer_inner = ctk.CTkFrame(parent, fg_color="transparent", corner_radius=0)
        answer_inner.pack(fill="both", expand=True, padx=18, pady=(0, 16))

        self.answer_text = ctk.CTkTextbox(
            answer_inner, font=ctk.CTkFont(family=FONT, size=11),
            wrap="word", border_width=0, corner_radius=0
        )
        self.answer_text.pack(side="left", fill="both", expand=True)

        a_scroll = ctk.CTkScrollbar(answer_inner, command=self.answer_text._textbox.yview)
        a_scroll.pack(side="right", fill="y")
        self.answer_text._textbox.configure(yscrollcommand=a_scroll.set)
        self.answer_text.configure(state="disabled")

    def _build_ai_tab(self):
        parent = self.tab_ai

        top = ctk.CTkFrame(parent, fg_color="transparent", corner_radius=0)
        top.pack(fill="x", padx=18, pady=(12, 6))

        self.section_ai = ctk.CTkLabel(
            top, text="",
            font=ctk.CTkFont(family=FONT, size=9, weight="bold"),
            text_color=COLORS["muted"]
        )
        self.section_ai.pack(side="left")

        self.ai_status_label = ctk.CTkLabel(
            top, text="", font=ctk.CTkFont(family=FONT, size=9),
            text_color=COLORS["muted"]
        )
        self.ai_status_label.pack(side="right")

        self.ai_quick_frame = ctk.CTkFrame(
            parent, fg_color="transparent", corner_radius=0
        )
        self.ai_quick_frame.pack(fill="x", padx=18, pady=(0, 8))
        self.ai_quick_buttons = []
        for task, label_key in AI_QUICK_TASKS:
            button = ctk.CTkButton(
                self.ai_quick_frame, text=self.t(label_key),
                command=lambda t=task: self.ask_ai(t),
                width=140, height=28, font=ctk.CTkFont(family=FONT, size=10),
                fg_color="transparent", border_width=1,
                text_color=("gray20", "gray80"),
                border_color=("gray60", "gray40")
            )
            button.pack(side="left", padx=(0, 6))
            self.ai_quick_buttons.append(button)

        self.ai_output = ctk.CTkTextbox(
            parent, font=ctk.CTkFont(family=FONT, size=11), wrap="word",
            border_width=1, corner_radius=8, fg_color=COLORS["ai_bg"]
        )
        self.ai_output.pack(fill="both", expand=True, padx=18, pady=(0, 8))
        self.ai_output.configure(state="disabled")

        self.ai_meta_frame = ctk.CTkFrame(
            parent, fg_color="transparent", corner_radius=0
        )
        self.ai_meta_frame.pack(fill="x", padx=18, pady=(0, 6))

        self.ai_sources_label = ctk.CTkLabel(
            self.ai_meta_frame, text=self.t("ai_sources") + ":",
            font=ctk.CTkFont(family=FONT, size=9, weight="bold"),
            text_color=COLORS["muted"]
        )
        self.ai_sources_label.pack(side="left", padx=(0, 8))

        self.ai_sources_frame = ctk.CTkScrollableFrame(
            self.ai_meta_frame, orientation="horizontal", height=26, corner_radius=6
        )
        self.ai_sources_frame.pack(side="left", fill="x", expand=True)

        self.ai_facts_label = ctk.CTkLabel(
            parent, text=self.t("ai_graph") + ":", anchor="w",
            font=ctk.CTkFont(family=FONT, size=9, weight="bold"),
            text_color=COLORS["muted"]
        )
        self.ai_facts_label.pack(fill="x", padx=18, pady=(2, 2))

        self.ai_facts_text = ctk.CTkTextbox(
            parent, font=ctk.CTkFont(family=FONT, size=10), wrap="word",
            border_width=0, corner_radius=0, height=70,
            fg_color=COLORS["ai_bg"]
        )
        self.ai_facts_text.pack(fill="x", padx=18, pady=(0, 8))
        self.ai_facts_text.configure(state="disabled")

        ask_row = ctk.CTkFrame(parent, fg_color="transparent", corner_radius=0)
        ask_row.pack(fill="x", padx=18, pady=(0, 12))

        self.ai_entry = ctk.CTkEntry(
            ask_row, placeholder_text=self.t("ai_placeholder"),
            font=ctk.CTkFont(family=FONT, size=11), height=34
        )
        self.ai_entry.pack(side="left", fill="x", expand=True, padx=(0, 8))
        self.ai_entry.bind("<Return>", lambda event: self.send_ai_question())

        self.ai_ask_btn = ctk.CTkButton(
            ask_row, text=self.t("ai_send"), command=self.send_ai_question,
            width=110, height=34,
            font=ctk.CTkFont(family=FONT, size=12, weight="bold")
        )
        self.ai_ask_btn.pack(side="left", padx=(0, 6))

        self.ai_clear_btn = ctk.CTkButton(
            ask_row, text=self.t("ai_clear_chat"), command=self.clear_ai_chat,
            width=110, height=34, fg_color="transparent", border_width=1,
            text_color=("gray20", "gray80"),
            border_color=("gray60", "gray40")
        )
        self.ai_clear_btn.pack(side="left")

    def _build_details_tab(self):
        parent = self.tab_details

        self.section_details = ctk.CTkLabel(
            parent, text=self.t("details_title"),
            font=ctk.CTkFont(family=FONT, size=9, weight="bold"),
            text_color=COLORS["muted"]
        )
        self.section_details.pack(anchor="w", padx=18, pady=(12, 6))

        grid = ctk.CTkFrame(parent, fg_color="transparent", corner_radius=0)
        grid.pack(fill="x", padx=18, pady=(0, 8))

        self.detail_labels: Dict[str, ctk.CTkLabel] = {}
        for row, key in enumerate(
            ("details_id", "details_level", "details_track", "details_answer",
             "details_weight", "details_modified")
        ):
            name = ctk.CTkLabel(
                grid, text=self.t(key) + ":", anchor="w",
                font=ctk.CTkFont(family=FONT, size=11, weight="bold"),
                text_color=COLORS["muted"]
            )
            name.grid(row=row, column=0, sticky="w", padx=(0, 12), pady=3)
            value = ctk.CTkLabel(
                grid, text="", anchor="w",
                font=ctk.CTkFont(family=FONT, size=11)
            )
            value.grid(row=row, column=1, sticky="w", pady=3)
            self.detail_labels[key] = value

        self.details_sources_label = ctk.CTkLabel(
            parent, text=self.t("details_sources") + ":",
            font=ctk.CTkFont(family=FONT, size=9, weight="bold"),
            text_color=COLORS["muted"]
        )
        self.details_sources_label.pack(fill="x", padx=18, pady=(8, 4))

        self.details_sources_text = ctk.CTkTextbox(
            parent, font=ctk.CTkFont(family=FONT, size=10), wrap="word",
            border_width=0, corner_radius=0, fg_color=COLORS["ai_bg"]
        )
        self.details_sources_text.pack(fill="x", padx=18, pady=(0, 8))
        self.details_sources_text.configure(state="disabled")

        self.details_entities_label = ctk.CTkLabel(
            parent, text=self.t("details_entities") + ":",
            font=ctk.CTkFont(family=FONT, size=9, weight="bold"),
            text_color=COLORS["muted"]
        )
        self.details_entities_label.pack(fill="x", padx=18, pady=(4, 4))

        self.details_entities_text = ctk.CTkTextbox(
            parent, font=ctk.CTkFont(family=FONT, size=10), wrap="word",
            border_width=0, corner_radius=0, height=80,
            fg_color=COLORS["ai_bg"]
        )
        self.details_entities_text.pack(fill="x", padx=18, pady=(0, 12))
        self.details_entities_text.configure(state="disabled")

    def _create_alternative_row(self, parent, index):
        letter = chr(65 + index)

        row = ctk.CTkFrame(
            parent, corner_radius=8, fg_color=COLORS["default_row"],
            border_width=1, border_color=("gray80", "gray25")
        )
        row.pack(fill="x", padx=18, pady=4)

        badge = ctk.CTkLabel(
            row, text=letter, width=34,
            font=ctk.CTkFont(family=FONT, size=12, weight="bold"),
            fg_color=COLORS["default_badge"], corner_radius=6
        )
        badge.pack(side="left", padx=(10, 12), pady=8)

        text = ctk.CTkLabel(
            row, text="", anchor="w", justify="left",
            font=ctk.CTkFont(family=FONT, size=12), wraplength=720
        )
        text.pack(side="left", fill="both", expand=True, pady=8, padx=(0, 12))

        for widget in (row, badge, text):
            widget.bind("<Button-1>", lambda e, l=letter: self.select_alternative(l))
            widget.bind(
                "<Enter>",
                lambda e, r=row, b=badge, l=letter: self._alt_hover(r, b, l, True),
            )
            widget.bind(
                "<Leave>",
                lambda e, r=row, b=badge, l=letter: self._alt_hover(r, b, l, False),
            )

        return {"frame": row, "badge": badge, "text": text, "letter": letter}

    def _alt_hover(self, row, badge, letter, entering):
        if self.selected_alternative.get() == letter or self.answer_revealed:
            return
        row.configure(fg_color=COLORS["hover_row"] if entering else COLORS["default_row"])
        badge.configure(fg_color=COLORS["hover_badge"] if entering else COLORS["default_badge"])

    def _bind_keys(self):
        for letter in "abcd":
            self.root.bind(letter, self._on_letter_key)
            self.root.bind(letter.upper(), self._on_letter_key)
        self.root.bind("<Return>", lambda e: self.toggle_answer())
        self.root.bind("<KP_Enter>", lambda e: self.toggle_answer())
        self.root.bind("<Left>", lambda e: self.previous_question())
        self.root.bind("<Right>", lambda e: self.next_question())
        self.root.bind("<Control-l>", lambda e: self._focus_ai_entry())
        self.root.bind("<Control-L>", lambda e: self._focus_ai_entry())

    def _on_letter_key(self, event):
        widget = self.root.focus_get()
        if isinstance(widget, (tk.Entry, ctk.CTkEntry, tk.Text, ctk.CTkTextbox)):
            return
        self.select_alternative(event.char.upper())

    def _focus_ai_entry(self):
        self.tabview.set("Tutor IA")
        self.ai_entry.focus_set()

    # ------------------------------------------------------------------
    # Fluxo de estudo
    # ------------------------------------------------------------------
    def refresh_alternatives(self):
        question = self.questions[self.current_question_index] if self.questions else None
        selected = self.selected_alternative.get()
        correct = question.correct_answer if question else None

        for row in self.alt_rows:
            letter = row["letter"]
            row_fg = COLORS["default_row"]
            badge_fg = COLORS["default_badge"]

            if self.answer_revealed and question:
                if letter == correct:
                    row_fg = COLORS["correct_bg"]
                    badge_fg = COLORS["correct"]
                elif letter == selected:
                    row_fg = COLORS["wrong_bg"]
                    badge_fg = COLORS["wrong"]
            elif letter == selected:
                row_fg = COLORS["selected"]
                badge_fg = COLORS["selected_badge"]

            row["frame"].configure(fg_color=row_fg)
            row["badge"].configure(fg_color=badge_fg)

    def select_alternative(self, letter):
        if not self.questions:
            return
        idx = self.current_question_index
        question = self.questions[idx]

        if letter not in question.alternatives:
            return

        previous = self.user_answers.get(idx)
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

        self.user_answers[idx] = letter
        is_correct = letter == question.correct_answer

        if not question.checked:
            if is_correct:
                self.performance["correct"] += 1
            else:
                self.performance["incorrect"] += 1
            question.checked = True
            question.was_correct = is_correct

        self.selected_alternative.set(letter)
        self.update_performance_display()
        self.refresh_alternatives()
        if self.answer_revealed:
            self._render_answer()
            self._refresh_details_tab()
        self.save_backup()

    def clear_selection(self):
        if not self.questions:
            return
        self.selected_alternative.set("")
        question_id = self.current_question_index

        if question_id in self.user_answers:
            question = self.questions[question_id]
            if question.checked:
                if question.was_correct:
                    self.performance["correct"] -= 1
                else:
                    self.performance["incorrect"] -= 1
                question.checked = False
                question.was_correct = None
            del self.user_answers[question_id]

        self.hide_answer()
        self.update_performance_display()
        self.refresh_alternatives()
        self.save_backup()

    def toggle_answer(self):
        if not self.questions:
            return
        if self.answer_revealed:
            self.hide_answer()
        else:
            self.reveal_answer()

    def reveal_answer(self):
        self.answer_revealed = True
        self.answer_panel.pack(fill="both", expand=True, pady=(0, 14))
        self.reveal_btn.configure(text=self.t("hide_answer"))
        self._render_answer()
        self.refresh_alternatives()

    def hide_answer(self):
        self.answer_revealed = False
        self.answer_panel.pack_forget()
        self.reveal_btn.configure(text=self.t("show_answer"))
        self.refresh_alternatives()

    def _set_text(self, widget, content):
        widget.configure(state="normal")
        widget.delete("0.0", "end")
        widget.insert("0.0", content)
        widget.configure(state="disabled")

    def _append_text(self, widget, content):
        widget.configure(state="normal")
        widget.insert("end", content)
        widget.see("end")
        widget.configure(state="disabled")

    def _render_answer(self):
        if not self.questions:
            return

        question = self.questions[self.current_question_index]
        user_answer = self.user_answers.get(self.current_question_index)

        if not question.has_answer or question.correct_answer is None:
            self.verdict_label.configure(text=self.t("no_answer"), text_color=COLORS["muted"])
            self.answer_line.configure(text="")
            self._set_text(self.answer_text, "")
            return

        correct = question.correct_answer

        if user_answer is None:
            self.verdict_label.configure(text=self.t("unanswered"), text_color=COLORS["muted"])
            self.answer_line.configure(text=self.t("correct_answer", a=correct))
        elif user_answer == correct:
            self.verdict_label.configure(
                text="✓  " + self.t("correct"), text_color=COLORS["correct"]
            )
            self.answer_line.configure(text=self.t("your_answer", a=user_answer))
        else:
            self.verdict_label.configure(
                text="✗  " + self.t("wrong"), text_color=COLORS["wrong"]
            )
            self.answer_line.configure(
                text=f"{self.t('your_answer', a=user_answer)}    ·    "
                     f"{self.t('correct_answer', a=correct)}"
            )

        explanation = question.explanation or ""
        if self.current_language == "english" and explanation:
            cached = self.translated_questions.get(
                self.current_question_index, {}
            ).get("explanation_en")
            if cached:
                explanation = cached
            else:
                self.translate_explanation_to_english()
                cached = self.translated_questions.get(
                    self.current_question_index, {}
                ).get("explanation_en")
                if cached:
                    explanation = cached

        self._set_text(self.answer_text, explanation)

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

        text = question.text_en
        if self.current_language == "portuguese":
            cached = self.translated_questions.get(
                self.current_question_index, {}
            ).get("text_pt")
            if cached:
                text = cached
            else:
                translated = self.translate_current_question_to_portuguese()
                if translated:
                    text = translated
        self._set_text(self.question_text, text)

        for row in self.alt_rows:
            alt = question.alternatives.get(row["letter"])
            row["text"].configure(text=alt.text if alt else "")

        self.refresh_alternatives()
        self.clear_ai_chat()
        self._refresh_details_tab()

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

    # ------------------------------------------------------------------
    # Tradução
    # ------------------------------------------------------------------
    def translate_current_question_to_portuguese(self) -> Optional[str]:
        if not self.questions or self.translator is None:
            return None
        question = self.questions[self.current_question_index]
        try:
            translated = self.translator.translate(question.text_en[:2000])
            self.translated_questions.setdefault(
                self.current_question_index, {}
            )["text_pt"] = translated
            return translated
        except Exception as error:  # noqa: BLE001
            print(f"Erro ao traduzir questão: {error}")
            return None

    def translate_explanation_to_english(self) -> Optional[str]:
        if not self.questions or self.translator is None:
            return None
        question = self.questions[self.current_question_index]
        if not question.explanation:
            return None
        try:
            translated = self.translator.translate(question.explanation[:4000])
            self.translated_questions.setdefault(
                self.current_question_index, {}
            )["explanation_en"] = translated
            return translated
        except Exception as error:  # noqa: BLE001
            print(f"Erro ao traduzir explicação: {error}")
            return None

    # ------------------------------------------------------------------
    # Busca
    # ------------------------------------------------------------------
    def open_search_dialog(self):
        dialog = ctk.CTkToplevel(self.root)
        dialog.title(self.t("search_title"))
        dialog.geometry("440x130")
        dialog.transient(self.root)
        dialog.grab_set()

        frame = ctk.CTkFrame(dialog, corner_radius=0)
        frame.pack(fill="both", expand=True, padx=16, pady=16)

        ctk.CTkLabel(
            frame, text=self.t("search_label"),
            font=ctk.CTkFont(family=FONT, size=12, weight="bold")
        ).pack(anchor="w")
        entry = ctk.CTkEntry(
            frame, textvariable=self.search_var,
            font=ctk.CTkFont(family=FONT, size=11), width=400
        )
        entry.pack(fill="x", pady=(8, 12))
        entry.focus_set()

        def submit(event=None):
            dialog.destroy()
            self.search_questions()

        entry.bind("<Return>", submit)
        ctk.CTkButton(frame, text=self.t("search_go"), command=submit).pack(anchor="e")

    def search_questions(self):
        search_term = self.search_var.get().strip().lower()

        if not search_term:
            messagebox.showinfo(self.t("search"), self.t("no_search_term"))
            return

        found_indices = self.find_question_indices(search_term)

        if not found_indices:
            messagebox.showinfo(self.t("search"), self.t("no_results", term=search_term))
            return

        if len(found_indices) == 1:
            self.current_question_index = found_indices[0]
            self.show_question()
        else:
            self.show_search_results_dialog(found_indices, search_term)

    def find_question_indices(self, search_term):
        found = []
        for i, question in enumerate(self.questions):
            if search_term in question.text_en.lower():
                found.append(i)
                continue
            cached = self.translated_questions.get(i, {}).get("text_pt", "")
            if cached and search_term in cached.lower():
                found.append(i)
                continue
            for alt in question.alternatives.values():
                if search_term in alt.text.lower():
                    found.append(i)
                    break
        return found

    def show_search_results_dialog(self, indices, search_term):
        results_window = ctk.CTkToplevel(self.root)
        results_window.title(self.t("results_title", term=search_term, n=len(indices)))
        results_window.geometry("660x460")
        results_window.transient(self.root)
        results_window.grab_set()

        scroll = ctk.CTkScrollableFrame(results_window, corner_radius=8)
        scroll.pack(fill="both", expand=True, padx=14, pady=14)

        for idx in indices:
            question = self.questions[idx]
            if self.current_language == "portuguese":
                preview = self.translated_questions.get(
                    idx, {}
                ).get("text_pt", question.text_en)
            else:
                preview = question.text_en
            if len(preview) > 110:
                preview = preview[:110] + "…"

            item = ctk.CTkFrame(scroll, corner_radius=6, fg_color=COLORS["default_row"])
            item.pack(fill="x", pady=2)

            ctk.CTkLabel(
                item, text=str(idx + 1), width=44,
                font=ctk.CTkFont(family=FONT, size=11, weight="bold"),
                text_color=COLORS["muted"]
            ).pack(side="left", padx=(10, 4), pady=8)
            ctk.CTkLabel(
                item, text=preview, anchor="w", justify="left",
                font=ctk.CTkFont(family=FONT, size=11), wraplength=500
            ).pack(side="left", fill="both", expand=True, pady=8, padx=(0, 10))

            item.bind("<Button-1>", lambda e, i=idx: self._go_to_question(i, results_window))

    def _go_to_question(self, idx, window):
        self.current_question_index = idx
        window.destroy()
        self.show_question()

    # Estatísticas
    def show_statistics(self):
        dialog = ctk.CTkToplevel(self.root)
        dialog.title(self.t("stats_title"))
        dialog.geometry("380x280")
        dialog.transient(self.root)
        dialog.grab_set()

        frame = ctk.CTkFrame(dialog, corner_radius=0)
        frame.pack(fill="both", expand=True, padx=20, pady=20)

        total = len(self.questions)
        answered = len([i for i in self.user_answers if i < total])
        unanswered = total - answered
        correct = self.performance["correct"]
        incorrect = self.performance["incorrect"]
        checked_total = correct + incorrect
        accuracy = (correct / checked_total * 100) if checked_total else 0
        completion = (answered / total * 100) if total else 0

        rows = [
            (self.t("total_questions"), str(total)),
            (self.t("answered"), str(answered)),
            (self.t("unanswered"), str(unanswered)),
            (self.t("completion"), f"{completion:.1f}%"),
            (self.t("correct_word"), str(correct)),
            (self.t("incorrect_word"), str(incorrect)),
            (self.t("performance"), f"{accuracy:.1f}%"),
        ]
        for row, (label, value) in enumerate(rows):
            ctk.CTkLabel(
                frame, text=label, anchor="w",
                font=ctk.CTkFont(family=FONT, size=12, weight="bold"),
                text_color=COLORS["muted"]
            ).grid(row=row, column=0, sticky="w", pady=4)
            ctk.CTkLabel(
                frame, text=value, anchor="e",
                font=ctk.CTkFont(family=FONT, size=12)
            ).grid(row=row, column=1, sticky="e", pady=4)

        frame.columnconfigure(0, weight=1)
        frame.columnconfigure(1, weight=1)

        if unanswered:
            ctk.CTkButton(
                frame, text=self.t("show_unanswered"),
                command=lambda: (dialog.destroy(), self.show_unanswered_questions())
            ).grid(row=len(rows), column=0, columnspan=2, pady=(14, 0))

    def show_unanswered_questions(self):
        unanswered = [
            i for i in range(len(self.questions))
            if i not in self.user_answers
        ]
        if not unanswered:
            messagebox.showinfo(
                self.t("all_answered_title"), self.t("all_answered_msg")
            )
            return

        dialog = ctk.CTkToplevel(self.root)
        dialog.title(self.t("unanswered_list", n=len(unanswered)))
        dialog.geometry("620x480")
        dialog.transient(self.root)
        dialog.grab_set()

        scroll = ctk.CTkScrollableFrame(dialog, corner_radius=8)
        scroll.pack(fill="both", expand=True, padx=14, pady=14)

        for idx in unanswered:
            question = self.questions[idx]
            preview = (
                self.translated_questions.get(idx, {}).get("text_pt", question.text_en)
                if self.current_language == "portuguese"
                else question.text_en
            )
            if len(preview) > 110:
                preview = preview[:110] + "…"

            item = ctk.CTkFrame(scroll, corner_radius=6, fg_color=COLORS["default_row"])
            item.pack(fill="x", pady=2)

            ctk.CTkLabel(
                item, text=str(idx + 1), width=44,
                font=ctk.CTkFont(family=FONT, size=11, weight="bold"),
                text_color=COLORS["muted"]
            ).pack(side="left", padx=(10, 4), pady=8)
            ctk.CTkLabel(
                item, text=preview, anchor="w", justify="left",
                font=ctk.CTkFont(family=FONT, size=11), wraplength=480
            ).pack(side="left", fill="both", expand=True, pady=8, padx=(0, 10))
            item.bind("<Button-1>", lambda e, i=idx: self._go_to_question(i, dialog))

    # ------------------------------------------------------------------
    # Edição
    # ------------------------------------------------------------------
    def edit_correct_answer(self):
        if not self.questions:
            return

        question = self.questions[self.current_question_index]

        new_answer = simpledialog.askstring(
            self.t("edit_answer_title"),
            self.t("edit_answer_prompt", a=question.correct_answer),
            initialvalue=question.correct_answer or "A"
        )

        if new_answer and new_answer.upper() in ["A", "B", "C", "D"]:
            new_answer = new_answer.upper()
            old_answer = question.correct_answer
            question.correct_answer = new_answer
            question.has_answer = True

            if self.current_question_index in self.user_answers:
                user_answer = self.user_answers[self.current_question_index]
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
            self.refresh_alternatives()
            if self.answer_revealed:
                self._render_answer()
            self._refresh_details_tab()
            messagebox.showinfo(self.t("ok"), self.t("edit_answer_updated", a=new_answer))
        elif new_answer:
            messagebox.showerror(self.t("error"), self.t("edit_answer_invalid"))

    def edit_explanation(self):
        if not self.questions:
            return

        question = self.questions[self.current_question_index]

        edit_window = ctk.CTkToplevel(self.root)
        edit_window.title(self.t("edit_explanation_title"))
        edit_window.geometry("660x480")
        edit_window.transient(self.root)
        edit_window.grab_set()

        main_frame = ctk.CTkFrame(edit_window, corner_radius=0)
        main_frame.pack(fill="both", expand=True, padx=16, pady=16)

        ctk.CTkLabel(
            main_frame, text=self.t("edit_explanation_label"),
            font=ctk.CTkFont(family=FONT, size=12, weight="bold")
        ).pack(anchor="w")

        explanation_text = ctk.CTkTextbox(
            main_frame, font=ctk.CTkFont(family=FONT, size=11),
            wrap="word", corner_radius=8
        )
        explanation_text.pack(fill="both", expand=True, pady=(8, 12))
        explanation_text.insert("0.0", question.explanation or "")

        button_frame = ctk.CTkFrame(main_frame, fg_color="transparent", corner_radius=0)
        button_frame.pack(fill="x")

        def save_explanation():
            question.explanation = explanation_text.get("0.0", "end").strip()
            if self.current_question_index in self.translated_questions:
                self.translated_questions[self.current_question_index].pop(
                    "explanation_en", None
                )
            self.save_backup()
            edit_window.destroy()
            if self.answer_revealed:
                self._render_answer()
            self._refresh_details_tab()
            messagebox.showinfo(self.t("ok"), self.t("edit_explanation_updated"))

        ctk.CTkButton(
            button_frame, text=self.t("save"), command=save_explanation
        ).pack(side="right")
        ctk.CTkButton(
            button_frame, text=self.t("cancel"), command=edit_window.destroy,
            width=110, fg_color="transparent", border_width=1,
            text_color=("gray20", "gray80"), border_color=("gray60", "gray40")
        ).pack(side="right", padx=(0, 8))

    # ------------------------------------------------------------------
    # Tutor IA
    # ------------------------------------------------------------------
    def ai_status(self) -> str:
        if not self.ai_enabled or self.pipeline is None:
            return self.t("ai_offline")
        try:
            if not self.pipeline.model_available():
                return self.t("ai_offline")
        except Exception:  # noqa: BLE001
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

    def toggle_ai(self):
        self.ai_enabled = not self.ai_enabled
        state = "on" if self.ai_enabled else "off"
        print(f"[ai] tutor {state}")
        self.ai_status_label.configure(text=self.ai_status())
        self._refresh_ai_buttons()

    def _refresh_ai_buttons(self):
        usable = (
            self.ai_enabled
            and self.pipeline is not None
            and self.pipeline.model_available()
        )
        state = "normal" if usable else "disabled"
        for button in self.ai_quick_buttons:
            button.configure(state=state)
        self.ai_ask_btn.configure(state=state)

    def ask_ai(self, task: str = "explain"):
        if not self.ai_enabled or self.pipeline is None or self.ai_worker is None:
            self._ai_show_message(self.t("ai_offline"))
            return
        if not self.questions:
            return
        if not self.pipeline.model_available():
            self._ai_show_message(self.t("ai_offline"))
            return

        question = self.questions[self.current_question_index]
        self._ai_prepare_output()
        self._ai_set_status(self.t("ai_thinking"))
        self.ai_streaming = True
        self._refresh_ai_buttons()
        self.ai_worker.ask(
            question,
            task=task,
            history=list(self.ai_history),
            language=self.answer_language(),
        )

    def send_ai_question(self):
        if not self.ai_enabled or self.pipeline is None or self.ai_worker is None:
            self._ai_show_message(self.t("ai_offline"))
            return
        message = self.ai_entry.get().strip()
        if not message:
            return
        self.ai_entry.delete(0, "end")
        self._ai_prepare_output(user_note=message)
        self._ai_set_status(self.t("ai_generating"))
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
        self._set_text(self.ai_output, "")
        self._set_text(self.ai_facts_text, "")
        self._clear_ai_chips()
        self._ai_set_status(self.t("ai_lang_indicator"))

    def _clear_ai_chips(self):
        for widget in list(self.ai_sources_frame.winfo_children()):
            widget.destroy()

    def _ai_prepare_output(self, user_note: Optional[str] = None):
        self._set_text(self.ai_output, "")
        if user_note:
            self._append_text(self.ai_output, f"❯ {user_note}\n\n")
        self._clear_ai_chips()
        self._set_text(self.ai_facts_text, "")

    def _ai_set_status(self, text: str):
        self.ai_status_label.configure(text=text)

    def _ai_show_message(self, text: str):
        self.tabview.set("Tutor IA")
        self._set_text(self.ai_output, text)
        self._set_text(self.ai_facts_text, "")
        self._clear_ai_chips()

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
            self._append_text(self.ai_output, event.get("text", ""))
        elif kind == "error":
            self.ai_streaming = False
            self._refresh_ai_buttons()
            self._ai_set_status(self.t("ai_error", msg=event.get("text", "")))
        elif kind == "done":
            self.ai_streaming = False
            self._refresh_ai_buttons()
            self._render_ai_result(event)
            self._ai_set_status(self.ai_status())
        elif kind == "finished":
            if self.ai_streaming:
                self.ai_streaming = False
                self._refresh_ai_buttons()
                self._ai_set_status(self.ai_status())

    def _render_ai_result(self, event: dict):
        text = event.get("text") or ""
        if not self.ai_output.get("0.0", "end").strip():
            self._set_text(self.ai_output, text)
        citations = event.get("citations") or []
        facts = event.get("graph_facts") or []

        self._clear_ai_chips()
        for citation in citations[:6]:
            chip = ctk.CTkButton(
                self.ai_sources_frame,
                text=citation.short_label(),
                width=150, height=22,
                font=ctk.CTkFont(family=FONT, size=9),
                fg_color=COLORS["chip"], hover_color=COLORS["chip"],
                text_color=("gray20", "gray80"), corner_radius=11
            )
            chip.pack(side="left", padx=(0, 4), pady=2)

        if facts:
            self._set_text(
                self.ai_facts_text,
                "\n".join(f"- {fact}" for fact in facts),
            )

        if text.strip():
            self.ai_history.append({"role": "assistant", "content": text})
            if len(self.ai_history) > 8:
                self.ai_history = self.ai_history[-8:]

    def rebuild_question_cache(self):
        if not self.ai_enabled or self.pipeline is None:
            messagebox.showinfo(self.t("menu_ai"), self.t("ai_offline"))
            return
        if not self.pipeline.is_ready():
            messagebox.showinfo(
                self.t("menu_ai"),
                "Banco vetorial ausente. Rode: python -m pipeline.build_vectorstore",
            )
            return
        self._ai_set_status(self.t("ingest_running"))

        def work():
            try:
                self.pipeline.question_cache.data = {}
                self.pipeline.precompute_questions(self.questions)
            except Exception as error:  # noqa: BLE001
                print(f"[ai] falha no cache: {error}")

        threading.Thread(target=work, daemon=True).start()

    def rebuild_knowledge_base(self):
        if not self.ai_enabled or self.pipeline is None:
            messagebox.showinfo(self.t("menu_ai"), self.t("ai_offline"))
            return
        messagebox.showinfo(
            self.t("menu_ai"),
            "Use os pipelines:\n"
            "python -m pipeline.extract_documents\n"
            "python -m pipeline.build_vectorstore\n"
            "python -m pipeline.build_kgraph\n"
            "python -m pipeline.precompute_cache",
        )

    def open_ai_settings(self):
        dialog = ctk.CTkToplevel(self.root)
        dialog.title(self.t("settings_title"))
        dialog.geometry("460x430")
        dialog.transient(self.root)
        dialog.grab_set()

        frame = ctk.CTkFrame(dialog, corner_radius=0)
        frame.pack(fill="both", expand=True, padx=18, pady=18)

        model_conf = self.settings.section("model")
        entries: Dict[str, Any] = {}

        row = 0
        for key, label_key, width in (
            ("chat_model", "settings_model", 380),
            ("embedding_model", "settings_embedding", 380),
        ):
            ctk.CTkLabel(
                frame, text=self.t(label_key), anchor="w",
                font=ctk.CTkFont(family=FONT, size=11, weight="bold"),
                text_color=COLORS["muted"]
            ).grid(row=row, column=0, sticky="w", pady=(8, 2))
            entry = ctk.CTkEntry(
                frame, width=width, font=ctk.CTkFont(family=FONT, size=11)
            )
            entry.insert(0, str(model_conf.get(key, "")))
            entry.grid(row=row + 1, column=0, sticky="w", pady=(0, 4))
            entries[key] = entry
            row += 2

        ctk.CTkLabel(
            frame, text=self.t("settings_temperature"), anchor="w",
            font=ctk.CTkFont(family=FONT, size=11, weight="bold"),
            text_color=COLORS["muted"]
        ).grid(row=row, column=0, sticky="w", pady=(8, 2))
        temp_entry = ctk.CTkEntry(
            frame, width=120, font=ctk.CTkFont(family=FONT, size=11)
        )
        temp_entry.insert(0, str(model_conf.get("temperature", 0.2)))
        temp_entry.grid(row=row + 1, column=0, sticky="w", pady=(0, 4))
        entries["temperature"] = temp_entry
        row += 2

        ctk.CTkLabel(
            frame, text=self.t("settings_topk"), anchor="w",
            font=ctk.CTkFont(family=FONT, size=11, weight="bold"),
            text_color=COLORS["muted"]
        ).grid(row=row, column=0, sticky="w", pady=(8, 2))
        topk_entry = ctk.CTkEntry(
            frame, width=120, font=ctk.CTkFont(family=FONT, size=11)
        )
        topk_entry.insert(0, str(self.settings.get("rag.top_k", 6)))
        topk_entry.grid(row=row + 1, column=0, sticky="w", pady=(0, 4))
        entries["top_k"] = topk_entry
        row += 2

        cache_var = tk.BooleanVar(
            value=bool(self.settings.get("cag.enabled", True))
        )
        ctk.CTkCheckBox(
            frame, text=self.t("settings_cache"), variable=cache_var
        ).grid(row=row, column=0, sticky="w", pady=(10, 2))

        def save():
            try:
                self.settings.set("model.chat_model", entries["chat_model"].get().strip())
                self.settings.set(
                    "model.embedding_model", entries["embedding_model"].get().strip()
                )
                self.settings.set(
                    "model.temperature", float(temp_entry.get() or 0.2)
                )
                self.settings.set("rag.top_k", int(topk_entry.get() or 6))
                self.settings.set("cag.enabled", bool(cache_var.get()))
                self.settings.save_local()
                if self.pipeline is not None:
                    self.pipeline.settings = self.settings
                    self.pipeline.model_conf = self.settings.section("model")
                    self.pipeline.rag_conf = self.settings.section("rag")
                    self.pipeline.client.chat_model = self.settings.get(
                        "model.chat_model"
                    )
                    self.pipeline.client.embedding_model = self.settings.get(
                        "model.embedding_model"
                    )
                    self.pipeline.cache.enabled = bool(self.settings.get("cag.enabled"))
                self.ai_status_label.configure(text=self.ai_status())
                self._refresh_details_tab()
                messagebox.showinfo(self.t("ok"), self.t("settings_saved"))
                dialog.destroy()
            except Exception as error:  # noqa: BLE001
                messagebox.showerror(self.t("error"), str(error))

        buttons = ctk.CTkFrame(frame, fg_color="transparent", corner_radius=0)
        buttons.grid(row=row + 1, column=0, sticky="e", pady=(14, 0))
        ctk.CTkButton(
            buttons, text=self.t("save"), command=save, width=110
        ).pack(side="right")
        ctk.CTkButton(
            buttons, text=self.t("cancel"), command=dialog.destroy, width=110,
            fg_color="transparent", border_width=1,
            text_color=("gray20", "gray80"), border_color=("gray60", "gray40")
        ).pack(side="right", padx=(0, 8))

    def _refresh_details_tab(self):
        if not self.questions:
            return
        question = self.questions[self.current_question_index]
        values = {
            "details_id": str(question.id),
            "details_level": question.level or "-",
            "details_track": question.track or "-",
            "details_answer": question.correct_answer
            or self.t("no_answer"),
            "details_weight": question.weight,
            "details_modified": (
                "sim" if question != self._original_by_index() else "não"
            ),
        }
        for key, value in values.items():
            label = self.detail_labels.get(key)
            if label is not None:
                label.configure(text=value)

        sources_lines: List[str] = []
        entities_lines: List[str] = []
        if self.pipeline is not None:
            try:
                retrieval = self.pipeline.retrieve(
                    question, use_cache=bool(self.settings.get("cag.precompute_questions"))
                )
                for citation in retrieval.citations:
                    sources_lines.append(f"{citation.label()}  (score {citation.score:.2f})")
                    sources_lines.append(f"    {citation.snippet[:180]}")
                for fact in retrieval.graph_facts:
                    entities_lines.append(f"- {fact}")
                if not entities_lines:
                    concepts = self.pipeline.graph.related_concepts(
                        retrieval.query, limit=8
                    )
                    entities_lines = [f"- {concept}" for concept in concepts]
            except Exception as error:  # noqa: BLE001
                sources_lines = [f"[erro] {error}"]
        else:
            sources_lines = [self.t("ai_offline")]

        self._set_text(
            self.details_sources_text, "\n".join(sources_lines) or "-"
        )
        self._set_text(
            self.details_entities_text, "\n".join(entities_lines) or "-"
        )

    def _original_by_index(self):
        index = self.current_question_index
        if 0 <= index < len(self.original_questions):
            return self.original_questions[index]
        return None


def main():
    settings = Settings.load()
    root = ctk.CTk()
    app = StudyApp(root, settings)
    root.mainloop()


if __name__ == "__main__":
    main()