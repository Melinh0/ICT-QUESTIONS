#!/usr/bin/env python3
# -*- coding: utf-8 -*-

import json
import tkinter as tk
from tkinter import messagebox, simpledialog
import customtkinter as ctk
from datetime import datetime
from deep_translator import GoogleTranslator
from pathlib import Path

BASE_DIR = Path(__file__).resolve().parent
QUESTIONS_PATH = BASE_DIR / "questoes_explicadas" / "explicacoes_completas.json"
BACKUP_PATH = BASE_DIR / "backup" / "study_backup.json"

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
}

UI = {
    "english": {
        "title": "Study Questions — HCIA Computing",
        "question_of": "Question {i} of {n}",
        "statement": "STATEMENT",
        "alternatives": "ALTERNATIVES",
        "answer": "ANSWER",
        "show_answer": "Reveal answer",
        "hide_answer": "Hide answer",
        "clear": "Clear selection",
        "prev": "← Previous",
        "next": "Next →",
        "lang_btn": "Português",
        "score": "✓ {c}  ·  ✗ {w}  ·  {p}%",
        "not_answered": "You haven't selected an alternative yet.",
        "no_answer": "This question has no defined answer.",
        "correct_answer": "Correct answer: {a}",
        "your_answer": "Your answer: {a}",
        "explanation": "EXPLANATION",
        "correct": "Correct!",
        "wrong": "Incorrect",
        "unanswered": "Not answered yet",
        "translating": "Translating…",
        "menu_file": "File",
        "menu_study": "Study",
        "menu_edit": "Edit",
        "menu_theme": "Theme",
        "menu_lang": "Language",
        "m_backup": "Save backup now",
        "m_exit": "Exit",
        "m_search": "Search questions…",
        "m_stats": "Statistics",
        "m_unanswered": "Unanswered questions",
        "m_edit_answer": "Edit correct answer",
        "m_edit_explanation": "Edit explanation",
        "m_light": "Light",
        "m_dark": "Dark",
        "search_title": "Search questions",
        "search_label": "Text to search:",
        "search_go": "Search",
        "results_title": "Results for '{term}' — {n} questions",
        "open_question": "Open question",
        "close": "Close",
        "select_question": "Please select a question from the list.",
        "stats_title": "Study statistics",
        "progress": "Progress",
        "performance": "Performance",
        "total_questions": "Total questions",
        "answered": "Answered",
        "unanswered": "Unanswered",
        "completion": "Completion",
        "correct_word": "Correct",
        "incorrect_word": "Incorrect",
        "show_unanswered": "Show unanswered questions",
        "all_answered_title": "All answered",
        "all_answered_msg": "All questions have been answered!",
        "edit_answer_title": "Edit correct answer",
        "edit_answer_prompt": "Current correct answer: {a}\n\nNew answer (A, B, C or D):",
        "edit_answer_updated": "Correct answer updated to: {a}",
        "edit_answer_invalid": "Please enter A, B, C or D.",
        "edit_explanation_title": "Edit explanation",
        "edit_explanation_label": "Current explanation:",
        "edit_explanation_updated": "Explanation updated.",
        "backup_saved": "Backup saved successfully!",
        "no_search_term": "Please enter a search term.",
        "no_results": "No questions found with: '{term}'.",
        "select_one": "Select a question from the list.",
        "unanswered_list": "Unanswered ({n})",
        "open": "Open",
        "cancel": "Cancel",
        "save": "Save",
        "ok": "OK",
        "error": "Error",
        "search": "Search",
        "selection": "Selection",
    },
    "portuguese": {
        "title": "Questões de Estudo — HCIA Computing",
        "question_of": "Questão {i} de {n}",
        "statement": "ENUNCIADO",
        "alternatives": "ALTERNATIVAS",
        "answer": "RESPOSTA",
        "show_answer": "Revelar resposta",
        "hide_answer": "Ocultar resposta",
        "clear": "Limpar seleção",
        "prev": "← Anterior",
        "next": "Próximo →",
        "lang_btn": "English",
        "score": "✓ {c}  ·  ✗ {w}  ·  {p}%",
        "not_answered": "Você ainda não selecionou uma alternativa.",
        "no_answer": "Esta questão não possui gabarito definido.",
        "correct_answer": "Resposta correta: {a}",
        "your_answer": "Sua resposta: {a}",
        "explanation": "EXPLICAÇÃO",
        "correct": "Correto!",
        "wrong": "Incorreto",
        "unanswered": "Sem resposta ainda",
        "translating": "Traduzindo…",
        "menu_file": "Arquivo",
        "menu_study": "Estudo",
        "menu_edit": "Editar",
        "menu_theme": "Tema",
        "menu_lang": "Idioma",
        "m_backup": "Salvar backup agora",
        "m_exit": "Sair",
        "m_search": "Buscar questões…",
        "m_stats": "Estatísticas",
        "m_unanswered": "Questões não respondidas",
        "m_edit_answer": "Editar gabarito",
        "m_edit_explanation": "Editar explicação",
        "m_light": "Claro",
        "m_dark": "Escuro",
        "search_title": "Buscar questões",
        "search_label": "Texto para buscar:",
        "search_go": "Buscar",
        "results_title": "Resultados para '{term}' — {n} questões",
        "open_question": "Abrir questão",
        "close": "Fechar",
        "select_question": "Selecione uma questão da lista.",
        "stats_title": "Estatísticas de estudo",
        "progress": "Progresso",
        "performance": "Desempenho",
        "total_questions": "Total de questões",
        "answered": "Respondidas",
        "unanswered": "Não respondidas",
        "completion": "Conclusão",
        "correct_word": "Acertos",
        "incorrect_word": "Erros",
        "show_unanswered": "Ver não respondidas",
        "all_answered_title": "Todas respondidas",
        "all_answered_msg": "Você já respondeu todas as questões!",
        "edit_answer_title": "Editar gabarito",
        "edit_answer_prompt": "Gabarito atual: {a}\n\nNova resposta (A, B, C ou D):",
        "edit_answer_updated": "Gabarito atualizado para: {a}",
        "edit_answer_invalid": "Informe A, B, C ou D.",
        "edit_explanation_title": "Editar explicação",
        "edit_explanation_label": "Explicação atual:",
        "edit_explanation_updated": "Explicação atualizada.",
        "backup_saved": "Backup salvo com sucesso!",
        "no_search_term": "Digite um termo para buscar.",
        "no_results": "Nenhuma questão encontrada com: '{term}'.",
        "select_one": "Selecione uma questão da lista.",
        "unanswered_list": "Não respondidas ({n})",
        "open": "Abrir",
        "cancel": "Cancelar",
        "save": "Salvar",
        "ok": "OK",
        "error": "Erro",
        "search": "Buscar",
        "selection": "Seleção",
    },
}


class StudyApp:
    def __init__(self, root):
        self.root = root
        self.root.title("Study Questions — HCIA Computing")
        self.root.geometry("1120x800")
        self.root.minsize(900, 650)

        self.questions = []
        self.original_questions = []
        self.current_question_index = 0
        self.current_language = "english"
        self.theme = "dark"
        self.translated_questions = {}
        self.translator = GoogleTranslator(source='auto', target='en')
        self.user_answers = {}
        self.performance = {'correct': 0, 'incorrect': 0}
        self.answer_revealed = False
        self.selected_alternative = tk.StringVar()
        self.search_var = tk.StringVar()

        self.load_questions()
        self.load_backup()

        ctk.set_appearance_mode(self.theme)
        ctk.set_default_color_theme("blue")

        self._build_menu()
        self._build_widgets()
        self._bind_keys()
        self.apply_language()
        self.show_question()
        self.calculate_performance_from_backup()

    # ------------------------------------------------------------------
    # i18n
    # ------------------------------------------------------------------

    def t(self, key, **kwargs):
        text = UI[self.current_language][key]
        return text.format(**kwargs) if kwargs else text

    def apply_language(self):
        self.root.title(self.t("title"))
        self.section_question.configure(text=self.t("statement"))
        self.section_alternatives.configure(text=self.t("alternatives"))
        self.section_answer.configure(text=self.t("answer"))
        self.lang_btn.configure(text=self.t("lang_btn"))
        self._update_theme_btn()
        self.clear_btn.configure(text=self.t("clear"))
        self.prev_btn.configure(text=self.t("prev"))
        self.next_btn.configure(text=self.t("next"))
        self.reveal_btn.configure(
            text=self.t("hide_answer") if self.answer_revealed else self.t("show_answer"))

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

        self.update_performance_display()
        self.show_question()

    def _update_theme_btn(self):
        if self.theme == "dark":
            text = "Light mode" if self.current_language == "english" else "Modo claro"
        else:
            text = "Dark mode" if self.current_language == "english" else "Modo escuro"
        self.theme_btn.configure(text=text)

    def toggle_language(self):
        if self.current_language == "english":
            self.current_language = "portuguese"
        else:
            self.current_language = "english"
        self.apply_language()

    def toggle_theme(self):
        self.theme = "light" if self.theme == "dark" else "dark"
        ctk.set_appearance_mode(self.theme)
        self._update_theme_btn()
        self.save_backup()

    # ------------------------------------------------------------------
    # Backup
    # ------------------------------------------------------------------

    def get_backup_path(self):
        return BACKUP_PATH

    def ensure_backup_dir(self):
        self.get_backup_path().parent.mkdir(parents=True, exist_ok=True)

    def save_backup(self):
        try:
            self.ensure_backup_dir()
            backup_data = {
                'timestamp': datetime.now().isoformat(),
                'theme': self.theme,
                'user_answers': {str(k): v for k, v in self.user_answers.items()},
                'performance': self.performance,
                'questions_modified': []
            }

            for i, question in enumerate(self.questions):
                modified_question = {
                    'id': question['id'],
                    'index': i,
                    'original_correct_answer': None,
                    'current_correct_answer': question['correct_answer'],
                    'explanation_pt': question['explanation_pt'],
                    'user_answered': i in self.user_answers,
                    'was_checked': bool(question.get('checked')),
                    'user_answer': self.user_answers.get(i)
                }

                original_question = next(
                    (q for q in self.original_questions if q['id'] == question['id']), None)
                if original_question:
                    modified_question['original_correct_answer'] = original_question['correct_answer']
                    modified_question['original_explanation'] = original_question['explanation_pt']

                if (modified_question['current_correct_answer'] != modified_question['original_correct_answer'] or
                        modified_question['explanation_pt'] != modified_question.get('original_explanation', '') or
                        modified_question['user_answered']):
                    backup_data['questions_modified'].append(modified_question)

            with open(self.get_backup_path(), 'w', encoding='utf-8') as f:
                json.dump(backup_data, f, ensure_ascii=False, indent=2)

        except Exception as e:
            print(f"Erro ao salvar backup: {str(e)}")
            import traceback
            traceback.print_exc()

    def load_backup(self):
        try:
            backup_path = self.get_backup_path()
            if not backup_path.exists():
                print("Backup não encontrado. Iniciando do zero.")
                return

            with open(backup_path, 'r', encoding='utf-8') as f:
                backup_data = json.load(f)

            if backup_data.get('theme') in ("dark", "light"):
                self.theme = backup_data['theme']

            user_answers = backup_data.get('user_answers', {})
            self.user_answers = {}
            for key_str, value in user_answers.items():
                try:
                    self.user_answers[int(key_str)] = value
                except (ValueError, TypeError):
                    continue

            self.performance = backup_data.get('performance', {'correct': 0, 'incorrect': 0})

            for modified_question in backup_data.get('questions_modified', []):
                question_id = modified_question['id']
                question_index = modified_question.get('index')

                if question_index is None:
                    for i, question in enumerate(self.questions):
                        if question['id'] == question_id:
                            question_index = i
                            break

                if question_index is not None and question_index < len(self.questions):
                    question = self.questions[question_index]

                    if modified_question['current_correct_answer']:
                        question['correct_answer'] = modified_question['current_correct_answer']
                        question['has_answer'] = True

                    if 'explanation_pt' in modified_question:
                        question['explanation_pt'] = modified_question['explanation_pt']

                    if modified_question.get('was_checked'):
                        question['checked'] = True
                        user_answer = modified_question.get('user_answer')
                        if user_answer:
                            question['was_correct'] = (user_answer == question['correct_answer'])

            print(f"Backup carregado: {len(self.user_answers)} questões respondidas")

        except Exception as e:
            print(f"Erro ao carregar backup: {str(e)}")
            import traceback
            traceback.print_exc()

    def manual_backup(self):
        self.save_backup()
        messagebox.showinfo("Backup", self.t("backup_saved"))

    # ------------------------------------------------------------------
    # Carregamento de questões
    # ------------------------------------------------------------------

    def calculate_performance_from_backup(self):
        try:
            correct = 0
            incorrect = 0

            for question_idx, user_answer in self.user_answers.items():
                if isinstance(question_idx, str):
                    question_idx = int(question_idx)

                if question_idx < len(self.questions):
                    question = self.questions[question_idx]
                    question['checked'] = True
                    is_correct = (user_answer == question['correct_answer'])
                    question['was_correct'] = is_correct

                    if is_correct:
                        correct += 1
                    else:
                        incorrect += 1

            self.performance['correct'] = correct
            self.performance['incorrect'] = incorrect
            self.update_performance_display()

        except Exception as e:
            print(f"Erro ao calcular desempenho: {str(e)}")
            import traceback
            traceback.print_exc()

    def load_questions(self):
        try:
            if not QUESTIONS_PATH.exists():
                messagebox.showerror("Erro", f"Arquivo não encontrado: {QUESTIONS_PATH}")
                return

            with open(QUESTIONS_PATH, 'r', encoding='utf-8') as f:
                data = json.load(f)

            self.questions = self.extract_questions_from_json(data)
            self.original_questions = self.extract_questions_from_json(data)

            if not self.questions:
                messagebox.showerror("Erro", "Nenhuma questão encontrada no arquivo")
                return

            print(f"Carregadas {len(self.questions)} questões")

        except Exception as e:
            messagebox.showerror("Erro", f"Erro ao carregar questões: {str(e)}")
            import traceback
            traceback.print_exc()

    def extract_questions_from_json(self, json_data):
        questions_dict = {}

        for item in json_data:
            if item['model'] == 'questions.Question':
                question_id = item['pk']
                questions_dict[question_id] = {
                    'id': question_id,
                    'text_en': item['fields']['text'],
                    'explanation_pt': item['fields']['explicacao'],
                    'alternatives': {},
                    'correct_answer': None,
                    'level': item['fields']['level'],
                    'track': item['fields']['track'],
                    'has_answer': item['fields']['has_answer'],
                    'weight': item['fields']['weight']
                }

        for item in json_data:
            if item['model'] == 'alternatives.Alternative':
                question_id = item['fields']['question']

                if question_id in questions_dict:
                    alternatives_count = len(questions_dict[question_id]['alternatives'])
                    letter = chr(65 + alternatives_count)

                    questions_dict[question_id]['alternatives'][letter] = {
                        'text': item['fields']['text'],
                        'is_correct': item['fields']['is_correct']
                    }

                    if item['fields']['is_correct']:
                        if questions_dict[question_id]['correct_answer'] is None:
                            questions_dict[question_id]['correct_answer'] = letter
                        else:
                            print(f"AVISO: Questão {question_id} tem múltiplas alternativas corretas. "
                                  f"Usando a primeira: {questions_dict[question_id]['correct_answer']}")

        return [questions_dict[key] for key in sorted(questions_dict.keys())]

    # ------------------------------------------------------------------
    # Interface (CustomTkinter)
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
        self.menu_study.add_command(label="Questões não respondidas",
                                    command=self.show_unanswered_questions)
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

    def _build_widgets(self):
        main = ctk.CTkFrame(self.root, corner_radius=0)
        main.pack(fill="both", expand=True, padx=24, pady=24)

        # --- Cabeçalho ---
        header = ctk.CTkFrame(main, fg_color="transparent", corner_radius=0)
        header.pack(fill="x", pady=(0, 16))

        self.counter_label = ctk.CTkLabel(
            header, text="",
            font=ctk.CTkFont(family=FONT, size=14, weight="bold"))
        self.counter_label.pack(side="left")

        progress_wrap = ctk.CTkFrame(header, fg_color="transparent", corner_radius=0)
        progress_wrap.pack(side="left", expand=True, fill="x", padx=24)
        self.progressbar = ctk.CTkProgressBar(progress_wrap, height=10)
        self.progressbar.pack(fill="x", pady=4)
        self.progressbar.set(0)

        self.score_label = ctk.CTkLabel(
            header, text="",
            font=ctk.CTkFont(family=FONT, size=11),
            text_color=COLORS["muted"])
        self.score_label.pack(side="left")

        self.lang_btn = ctk.CTkButton(
            header, text="Português", command=self.toggle_language,
            width=100, fg_color="transparent", border_width=1,
            text_color=("gray20", "gray80"),
            border_color=("gray60", "gray40"))
        self.lang_btn.pack(side="left", padx=(16, 4))

        self.theme_btn = ctk.CTkButton(
            header, text="Modo claro", command=self.toggle_theme,
            width=100, fg_color="transparent", border_width=1,
            text_color=("gray20", "gray80"),
            border_color=("gray60", "gray40"))
        self.theme_btn.pack(side="left")

        # --- Cartão do enunciado ---
        qcard = ctk.CTkFrame(main, corner_radius=12)
        qcard.pack(fill="both", expand=True, pady=(0, 14))

        self.section_question = ctk.CTkLabel(
            qcard, text="ENUNCIADO",
            font=ctk.CTkFont(family=FONT, size=9, weight="bold"),
            text_color=COLORS["muted"])
        self.section_question.pack(anchor="w", padx=24, pady=(18, 8))

        question_inner = ctk.CTkFrame(qcard, fg_color="transparent", corner_radius=0)
        question_inner.pack(fill="both", expand=True, padx=24, pady=(0, 20))

        self.question_text = ctk.CTkTextbox(
            question_inner, font=ctk.CTkFont(family=FONT, size=13),
            wrap="word", border_width=0, corner_radius=0)
        self.question_text.pack(side="left", fill="both", expand=True)

        q_scroll = ctk.CTkScrollbar(question_inner,
                                      command=self.question_text._textbox.yview)
        q_scroll.pack(side="right", fill="y")
        self.question_text._textbox.configure(yscrollcommand=q_scroll.set)
        self.question_text.configure(state="disabled")

        # --- Cartão das alternativas ---
        acard = ctk.CTkFrame(main, corner_radius=12)
        acard.pack(fill="x", pady=(0, 14))

        self.section_alternatives = ctk.CTkLabel(
            acard, text="ALTERNATIVAS",
            font=ctk.CTkFont(family=FONT, size=9, weight="bold"),
            text_color=COLORS["muted"])
        self.section_alternatives.pack(anchor="w", padx=18, pady=(16, 10))

        self.alt_rows = []
        for i in range(4):
            self.alt_rows.append(self._create_alternative_row(acard, i))

        # --- Painel de resposta ---
        self.answer_panel = ctk.CTkFrame(main, corner_radius=12)

        self.verdict_label = ctk.CTkLabel(
            self.answer_panel, text="",
            font=ctk.CTkFont(family=FONT, size=15, weight="bold"))
        self.verdict_label.pack(anchor="w", padx=24, pady=(18, 4))

        self.answer_line = ctk.CTkLabel(
            self.answer_panel, text="",
            font=ctk.CTkFont(family=FONT, size=11))
        self.answer_line.pack(anchor="w", padx=24, pady=(0, 10))

        self.section_answer = ctk.CTkLabel(
            self.answer_panel, text="EXPLICAÇÃO",
            font=ctk.CTkFont(family=FONT, size=9, weight="bold"),
            text_color=COLORS["muted"])
        self.section_answer.pack(anchor="w", padx=24, pady=(0, 6))

        answer_inner = ctk.CTkFrame(self.answer_panel, fg_color="transparent", corner_radius=0)
        answer_inner.pack(fill="both", expand=True, padx=24, pady=(0, 20))

        self.answer_text = ctk.CTkTextbox(
            answer_inner, font=ctk.CTkFont(family=FONT, size=11),
            wrap="word", border_width=0, corner_radius=0)
        self.answer_text.pack(side="left", fill="both", expand=True)

        a_scroll = ctk.CTkScrollbar(answer_inner,
                                      command=self.answer_text._textbox.yview)
        a_scroll.pack(side="right", fill="y")
        self.answer_text._textbox.configure(yscrollcommand=a_scroll.set)
        self.answer_text.configure(state="disabled")

        # --- Rodapé ---
        footer = ctk.CTkFrame(main, fg_color="transparent", corner_radius=0)
        footer.pack(fill="x", pady=(16, 0))

        self.clear_btn = ctk.CTkButton(
            footer, text="Limpar seleção", command=self.clear_selection,
            width=130, fg_color="transparent", border_width=1,
            text_color=("gray20", "gray80"),
            border_color=("gray60", "gray40"))
        self.clear_btn.pack(side="left")

        footer_spacer_left = ctk.CTkFrame(footer, fg_color="transparent", corner_radius=0)
        footer_spacer_left.pack(side="left", expand=True)

        self.reveal_btn = ctk.CTkButton(
            footer, text="Revelar resposta", command=self.toggle_answer,
            width=170, height=38,
            font=ctk.CTkFont(family=FONT, size=12, weight="bold"))
        self.reveal_btn.pack(side="left")

        footer_spacer_right = ctk.CTkFrame(footer, fg_color="transparent", corner_radius=0)
        footer_spacer_right.pack(side="left", expand=True)

        nav = ctk.CTkFrame(footer, fg_color="transparent", corner_radius=0)
        nav.pack(side="right")

        self.prev_btn = ctk.CTkButton(nav, text="← Anterior",
                                        command=self.previous_question, width=110)
        self.prev_btn.pack(side="left", padx=(0, 6))

        self.next_btn = ctk.CTkButton(nav, text="Próximo →",
                                       command=self.next_question, width=110)
        self.next_btn.pack(side="right")

    def _create_alternative_row(self, parent, index):
        letter = chr(65 + index)

        row = ctk.CTkFrame(parent, corner_radius=8, fg_color=COLORS["default_row"],
                             border_width=1,
                             border_color=("gray80", "gray25"))
        row.pack(fill="x", padx=18, pady=4)

        badge = ctk.CTkLabel(
            row, text=letter, width=34,
            font=ctk.CTkFont(family=FONT, size=12, weight="bold"),
            fg_color=COLORS["default_badge"], corner_radius=6)
        badge.pack(side="left", padx=(10, 12), pady=8)

        text = ctk.CTkLabel(
            row, text="", anchor="w", justify="left",
            font=ctk.CTkFont(family=FONT, size=12), wraplength=720)
        text.pack(side="left", fill="both", expand=True, pady=8, padx=(0, 12))

        for widget in (row, badge, text):
            widget.bind("<Button-1>", lambda e, l=letter: self.select_alternative(l))
            widget.bind("<Enter>", lambda e, r=row, b=badge, l=letter:
                        self._alt_hover(r, b, l, True))
            widget.bind("<Leave>", lambda e, r=row, b=badge, l=letter:
                        self._alt_hover(r, b, l, False))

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

    def _on_letter_key(self, event):
        widget = self.root.focus_get()
        if isinstance(widget, (tk.Entry, ctk.CTkEntry, tk.Text, ctk.CTkTextbox)):
            return
        self.select_alternative(event.char.upper())

    # ------------------------------------------------------------------
    # Fluxo de estudo
    # ------------------------------------------------------------------

    def refresh_alternatives(self):
        question = self.questions[self.current_question_index] if self.questions else None
        selected = self.selected_alternative.get()
        correct = question['correct_answer'] if question else None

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

        if letter not in question['alternatives']:
            return

        previous = self.user_answers.get(idx)
        if previous == letter:
            return

        if question.get('checked'):
            if previous is not None:
                if previous == question['correct_answer']:
                    self.performance['correct'] -= 1
                else:
                    self.performance['incorrect'] -= 1
            question['checked'] = False
            question.pop('was_correct', None)

        self.user_answers[idx] = letter
        is_correct = (letter == question['correct_answer'])

        if not question.get('checked'):
            if is_correct:
                self.performance['correct'] += 1
            else:
                self.performance['incorrect'] += 1
            question['checked'] = True
            question['was_correct'] = is_correct

        self.selected_alternative.set(letter)
        self.update_performance_display()
        self.refresh_alternatives()
        if self.answer_revealed:
            self._render_answer()
        self.save_backup()

    def clear_selection(self):
        if not self.questions:
            return
        self.selected_alternative.set('')
        question_id = self.current_question_index

        if question_id in self.user_answers:
            question = self.questions[question_id]
            if question.get('checked'):
                if question.get('was_correct'):
                    self.performance['correct'] -= 1
                else:
                    self.performance['incorrect'] -= 1
                question['checked'] = False
                question.pop('was_correct', None)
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

    def _render_answer(self):
        if not self.questions:
            return

        question = self.questions[self.current_question_index]
        user_answer = self.user_answers.get(self.current_question_index)

        if not question['has_answer'] or question['correct_answer'] is None:
            self.verdict_label.configure(text=self.t("no_answer"),
                                           text_color=COLORS["muted"])
            self.answer_line.configure(text="")
            self._set_text(self.answer_text, "")
            return

        correct = question['correct_answer']

        if user_answer is None:
            self.verdict_label.configure(text=self.t("unanswered"),
                                           text_color=COLORS["muted"])
            self.answer_line.configure(text=self.t("correct_answer", a=correct))
        elif user_answer == correct:
            self.verdict_label.configure(text="✓  " + self.t("correct"),
                                           text_color=COLORS["correct"])
            self.answer_line.configure(text=self.t("your_answer", a=user_answer))
        else:
            self.verdict_label.configure(text="✗  " + self.t("wrong"),
                                           text_color=COLORS["wrong"])
            self.answer_line.configure(
                text=f"{self.t('your_answer', a=user_answer)}    ·    "
                     f"{self.t('correct_answer', a=correct)}")

        explanation = question['explanation_pt'] or ""
        if self.current_language == "english" and explanation:
            cached = self.translated_questions.get(
                self.current_question_index, {}).get('explanation_en')
            if cached:
                explanation = cached
            else:
                self.translate_explanation_to_english()
                cached = self.translated_questions.get(
                    self.current_question_index, {}).get('explanation_en')
                if cached:
                    explanation = cached

        self._set_text(self.answer_text, explanation)

    def show_question(self):
        if not self.questions:
            return

        question = self.questions[self.current_question_index]
        self.hide_answer()

        self.counter_label.configure(
            text=self.t("question_of",
                        i=self.current_question_index + 1,
                        n=len(self.questions))
            + f"  ·  {question['level']} · {question['track']}")

        if self.current_question_index in self.user_answers:
            self.selected_alternative.set(self.user_answers[self.current_question_index])
        else:
            self.selected_alternative.set('')

        text = question['text_en']
        if self.current_language == "portuguese":
            cached = self.translated_questions.get(
                self.current_question_index, {}).get('text_pt')
            if cached:
                text = cached
            else:
                translated = self.translate_current_question_to_portuguese()
                if translated:
                    text = translated
        self._set_text(self.question_text, text)

        for row in self.alt_rows:
            alt = question['alternatives'].get(row["letter"])
            row["text"].configure(text=alt['text'] if alt else "")

        self.refresh_alternatives()

    def update_performance_display(self):
        correct = self.performance['correct']
        incorrect = self.performance['incorrect']
        total = correct + incorrect
        score = (correct / total * 100) if total else 0
        self.score_label.configure(text=self.t("score", c=correct, w=incorrect,
                                                 p=f"{score:.1f}"))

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

        ctk.CTkLabel(frame, text=self.t("search_label"),
                       font=ctk.CTkFont(family=FONT, size=12, weight="bold")).pack(anchor="w")
        entry = ctk.CTkEntry(frame, textvariable=self.search_var,
                               font=ctk.CTkFont(family=FONT, size=11), width=400)
        entry.pack(fill="x", pady=(8, 12))
        entry.focus_set()

        def submit(event=None):
            dialog.destroy()
            self.search_questions()

        entry.bind("<Return>", submit)
        ctk.CTkButton(frame, text=self.t("search_go"),
                        command=submit).pack(anchor="e")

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
            if search_term in question['text_en'].lower():
                found.append(i)
                continue
            cached = self.translated_questions.get(i, {}).get('text_pt', '')
            if cached and search_term in cached.lower():
                found.append(i)
                continue
            for alt in question['alternatives'].values():
                if search_term in alt['text'].lower():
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
                preview = self.translated_questions.get(idx, {}).get('text_pt',
                                                                      question['text_en'])
            else:
                preview = question['text_en']
            if len(preview) > 110:
                preview = preview[:110] + "…"

            item = ctk.CTkFrame(scroll, corner_radius=6,
                                  fg_color=COLORS["default_row"])
            item.pack(fill="x", pady=2)

            ctk.CTkLabel(item, text=str(idx + 1), width=44,
                           font=ctk.CTkFont(family=FONT, size=11, weight="bold"),
                           text_color=COLORS["muted"]).pack(side="left",
                                                             padx=(10, 4), pady=8)
            ctk.CTkLabel(item, text=preview, anchor="w", justify="left",
                           font=ctk.CTkFont(family=FONT, size=11),
                           wraplength=500).pack(side="left", fill="both",
                                                 expand=True, pady=8, padx=(0, 10))

            item.bind("<Button-1>", lambda e, i=idx: self._go_to_question(i, results_window))

    def _go_to_question(self, idx, window):
        self.current_question_index = idx
        window.destroy()
        self.show_question()

    # ------------------------------------------------------------------
    # Edição
    # ------------------------------------------------------------------

    def edit_correct_answer(self):
        if not self.questions:
            return

        question = self.questions[self.current_question_index]

        new_answer = simpledialog.askstring(
            self.t("edit_answer_title"),
            self.t("edit_answer_prompt", a=question['correct_answer']),
            initialvalue=question['correct_answer'] or "A"
        )

        if new_answer and new_answer.upper() in ['A', 'B', 'C', 'D']:
            old_answer = question['correct_answer']
            question['correct_answer'] = new_answer.upper()
            question['has_answer'] = True

            if self.current_question_index in self.user_answers:
                user_answer = self.user_answers[self.current_question_index]
                was_correct = (user_answer == old_answer) if old_answer else False
                is_correct_now = (user_answer == new_answer.upper())

                if question.get('checked'):
                    if was_correct and not is_correct_now:
                        self.performance['correct'] -= 1
                        self.performance['incorrect'] += 1
                    elif not was_correct and is_correct_now:
                        self.performance['correct'] += 1
                        self.performance['incorrect'] -= 1
                    question['was_correct'] = is_correct_now

            self.update_performance_display()
            self.save_backup()
            self.refresh_alternatives()
            if self.answer_revealed:
                self._render_answer()
            messagebox.showinfo(self.t("ok"),
                                  self.t("edit_answer_updated", a=new_answer.upper()))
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

        ctk.CTkLabel(main_frame, text=self.t("edit_explanation_label"),
                       font=ctk.CTkFont(family=FONT, size=12, weight="bold")).pack(anchor="w")

        explanation_text = ctk.CTkTextbox(
            main_frame, font=ctk.CTkFont(family=FONT, size=11),
            wrap="word", corner_radius=8)
        explanation_text.pack(fill="both", expand=True, pady=(8, 12))
        explanation_text.insert("0.0", question['explanation_pt'] or "")

        button_frame = ctk.CTkFrame(main_frame, fg_color="transparent", corner_radius=0)
        button_frame.pack(fill="x")

        def save_explanation():
            question['explanation_pt'] = explanation_text.get("0.0", "end").strip()
            if self.current_question_index in self.translated_questions:
                self.translated_questions[self.current_question_index].pop('explanation_en', None)
            self.save_backup()
            messagebox.showinfo(self.t("ok"), self.t("edit_explanation_updated"))
            edit_window.destroy()
            if self.answer_revealed:
                self._render_answer()

        ctk.CTkButton(button_frame, text=self.t("save"),
                        command=save_explanation).pack(side="right", padx=(6, 0))
        ctk.CTkButton(button_frame, text=self.t("cancel"),
                        command=edit_window.destroy,
                        fg_color="transparent", border_width=1,
                        text_color=("gray20", "gray80"),
                        border_color=("gray60", "gray40")).pack(side="right")

    # ------------------------------------------------------------------
    # Tradução
    # ------------------------------------------------------------------

    def translate_current_question_to_portuguese(self):
        try:
            question = self.questions[self.current_question_index]
            self.translator.target = 'pt'
            translated_text = self.translator.translate(question['text_en'])
            self.translated_questions.setdefault(
                self.current_question_index, {})['text_pt'] = translated_text
            return translated_text
        except Exception as e:
            print(f"Erro ao traduzir questão: {str(e)}")
            return None
        finally:
            self.translator.target = 'en'

    def translate_explanation_to_english(self):
        try:
            question = self.questions[self.current_question_index]
            if question['explanation_pt']:
                translated = self.translator.translate(question['explanation_pt'])
                self.translated_questions.setdefault(
                    self.current_question_index, {})['explanation_en'] = translated
        except Exception as e:
            print(f"Erro ao traduzir explicação: {str(e)}")

    # ------------------------------------------------------------------
    # Estatísticas
    # ------------------------------------------------------------------

    def show_statistics(self):
        answered_count = len([i for i in self.user_answers if i < len(self.questions)])
        total_questions = len(self.questions)
        unanswered_count = total_questions - answered_count

        correct_count = 0
        incorrect_count = 0
        for question_idx, user_answer in self.user_answers.items():
            if isinstance(question_idx, str):
                question_idx = int(question_idx)
            if question_idx < len(self.questions):
                if user_answer == self.questions[question_idx]['correct_answer']:
                    correct_count += 1
                else:
                    incorrect_count += 1

        if answered_count > 0:
            correct_percentage = (correct_count / answered_count) * 100
            incorrect_percentage = (incorrect_count / answered_count) * 100
            completion_percentage = (answered_count / total_questions) * 100
        else:
            correct_percentage = incorrect_percentage = completion_percentage = 0

        stats_window = ctk.CTkToplevel(self.root)
        stats_window.title(self.t("stats_title"))
        stats_window.geometry("460x440")
        stats_window.transient(self.root)
        stats_window.grab_set()

        main_frame = ctk.CTkFrame(stats_window, corner_radius=0)
        main_frame.pack(fill="both", expand=True, padx=22, pady=22)

        ctk.CTkLabel(main_frame, text=self.t("stats_title"),
                       font=ctk.CTkFont(family=FONT, size=14, weight="bold")).pack(
            pady=(0, 18))

        stats_frame = ctk.CTkFrame(main_frame, corner_radius=8)
        stats_frame.pack(fill="x", pady=(0, 12))
        ctk.CTkLabel(stats_frame, text=self.t("progress"),
                       font=ctk.CTkFont(family=FONT, size=9, weight="bold"),
                       text_color=COLORS["muted"]).pack(anchor="w",
                                                         padx=16, pady=(12, 8))
        for label in (
            f"{self.t('total_questions')}: {total_questions}",
            f"{self.t('answered')}: {answered_count}",
            f"{self.t('unanswered')}: {unanswered_count}",
            f"{self.t('completion')}: {completion_percentage:.1f}%"
        ):
            ctk.CTkLabel(stats_frame, text=label,
                           font=ctk.CTkFont(family=FONT, size=11)).pack(
                anchor="w", padx=16, pady=2)
        ctk.CTkLabel(stats_frame, text="").pack(pady=6)

        perf_frame = ctk.CTkFrame(main_frame, corner_radius=8)
        perf_frame.pack(fill="x", pady=(0, 12))
        ctk.CTkLabel(perf_frame, text=self.t("performance"),
                       font=ctk.CTkFont(family=FONT, size=9, weight="bold"),
                       text_color=COLORS["muted"]).pack(anchor="w",
                                                         padx=16, pady=(12, 8))
        ctk.CTkLabel(perf_frame,
                       text=f"{self.t('correct_word')}: {correct_count} ({correct_percentage:.1f}%)",
                       font=ctk.CTkFont(family=FONT, size=11),
                       text_color=COLORS["correct"]).pack(anchor="w", padx=16, pady=2)
        ctk.CTkLabel(perf_frame,
                       text=f"{self.t('incorrect_word')}: {incorrect_count} ({incorrect_percentage:.1f}%)",
                       font=ctk.CTkFont(family=FONT, size=11),
                       text_color=COLORS["wrong"]).pack(anchor="w", padx=16, pady=2)
        ctk.CTkLabel(perf_frame, text="").pack(pady=6)

        ctk.CTkButton(main_frame, text=self.t("show_unanswered"),
                        command=self.show_unanswered_questions).pack(pady=(8, 0))

    def show_unanswered_questions(self):
        unanswered_indices = [i for i in range(len(self.questions))
                              if i not in self.user_answers]

        if not unanswered_indices:
            messagebox.showinfo(self.t("all_answered_title"), self.t("all_answered_msg"))
            return

        window = ctk.CTkToplevel(self.root)
        window.title(self.t("unanswered_list", n=len(unanswered_indices)))
        window.geometry("660x460")
        window.transient(self.root)
        window.grab_set()

        scroll = ctk.CTkScrollableFrame(window, corner_radius=8)
        scroll.pack(fill="both", expand=True, padx=14, pady=(14, 10))

        for idx in unanswered_indices:
            question = self.questions[idx]
            item = ctk.CTkFrame(scroll, corner_radius=6,
                                  fg_color=COLORS["default_row"])
            item.pack(fill="x", pady=2)

            ctk.CTkLabel(item, text=str(idx + 1), width=44,
                           font=ctk.CTkFont(family=FONT, size=11, weight="bold"),
                           text_color=COLORS["muted"]).pack(side="left",
                                                             padx=(10, 4), pady=8)
            ctk.CTkLabel(item, text=question['text_en'][:90] + "…",
                           anchor="w", justify="left",
                           font=ctk.CTkFont(family=FONT, size=11),
                           wraplength=500).pack(side="left", fill="both",
                                                 expand=True, pady=8, padx=(0, 10))

            item.bind("<Button-1>",
                      lambda e, i=idx: self._go_to_question(i, window))

        button_frame = ctk.CTkFrame(window, fg_color="transparent", corner_radius=0)
        button_frame.pack(fill="x", padx=14, pady=(0, 14))
        ctk.CTkButton(button_frame, text=self.t("close"),
                        command=window.destroy).pack(side="right")


def main():
    root = ctk.CTk()
    app = StudyApp(root)

    def on_closing():
        app.save_backup()
        root.destroy()

    root.protocol("WM_DELETE_WINDOW", on_closing)
    root.mainloop()


if __name__ == "__main__":
    main()
