from __future__ import annotations

from tkinter import messagebox, simpledialog
from typing import TYPE_CHECKING

import customtkinter as ctk

from ui.theme import COLORS, FONT

if TYPE_CHECKING:
    from ui.app import StudyApp


def _open(app: "StudyApp", index: int, window):
    window.destroy()
    app.jump_to_question(index)


def _question_row(parent, app: "StudyApp", index: int, window):
    preview = app.preview_text(index)
    if len(preview) > 110:
        preview = preview[:110] + "…"

    item = ctk.CTkFrame(parent, corner_radius=6, fg_color=COLORS["default_row"])
    item.pack(fill="x", pady=2)

    number = ctk.CTkLabel(
        item,
        text=str(index + 1),
        width=44,
        font=ctk.CTkFont(family=FONT, size=11, weight="bold"),
        text_color=COLORS["muted"],
    )
    number.pack(side="left", padx=(10, 4), pady=8)

    label = ctk.CTkLabel(
        item,
        text=preview,
        anchor="w",
        justify="left",
        font=ctk.CTkFont(family=FONT, size=11),
        wraplength=520,
    )
    label.pack(side="left", fill="both", expand=True, pady=8, padx=(0, 10))

    for widget in (item, number, label):
        widget.bind("<Button-1>", lambda _event, i=index: _open(app, i, window))


def open_search(app: "StudyApp"):
    dialog = ctk.CTkToplevel(app.root)
    dialog.title(app.t("search_title"))
    dialog.geometry("660x560")
    dialog.transient(app.root)
    dialog.grab_set()

    frame = ctk.CTkFrame(dialog, corner_radius=0)
    frame.pack(fill="both", expand=True, padx=14, pady=14)

    ctk.CTkLabel(
        frame,
        text=app.t("search_label"),
        font=ctk.CTkFont(family=FONT, size=12, weight="bold"),
    ).pack(anchor="w")

    entry = ctk.CTkEntry(frame, font=ctk.CTkFont(family=FONT, size=11), height=32)
    entry.pack(fill="x", pady=(6, 10))
    entry.focus_set()

    results = ctk.CTkScrollableFrame(frame, corner_radius=8)
    results.pack(fill="both", expand=True)

    def run(event=None):
        for child in results.winfo_children():
            child.destroy()
        term = entry.get().strip().lower()
        if not term:
            messagebox.showinfo(app.t("search"), app.t("no_search_term"), parent=dialog)
            return
        indices = app.find_question_indices(term)
        if not indices:
            ctk.CTkLabel(
                results,
                text=app.t("no_results", term=term),
                font=ctk.CTkFont(family=FONT, size=11),
                text_color=COLORS["muted"],
            ).pack(anchor="w", padx=8, pady=8)
            return
        for index in indices:
            _question_row(results, app, index, dialog)

    entry.bind("<Return>", run)
    ctk.CTkButton(frame, text=app.t("search_go"), command=run).pack(anchor="e", pady=(0, 8))


def open_unanswered(app: "StudyApp"):
    unanswered = [i for i in range(len(app.questions)) if i not in app.user_answers]
    if not unanswered:
        messagebox.showinfo(app.t("all_answered_title"), app.t("all_answered_msg"))
        return

    dialog = ctk.CTkToplevel(app.root)
    dialog.title(app.t("unanswered_list", n=len(unanswered)))
    dialog.geometry("660x520")
    dialog.transient(app.root)
    dialog.grab_set()

    scroll = ctk.CTkScrollableFrame(dialog, corner_radius=8)
    scroll.pack(fill="both", expand=True, padx=14, pady=14)

    for index in unanswered:
        _question_row(scroll, app, index, dialog)


def open_stats(app: "StudyApp"):
    dialog = ctk.CTkToplevel(app.root)
    dialog.title(app.t("stats_title"))
    dialog.geometry("400x320")
    dialog.transient(app.root)
    dialog.grab_set()

    frame = ctk.CTkFrame(dialog, corner_radius=0)
    frame.pack(fill="both", expand=True, padx=20, pady=20)

    total = len(app.questions)
    answered = len([i for i in app.user_answers if i < total])
    correct = app.performance["correct"]
    incorrect = app.performance["incorrect"]
    checked = correct + incorrect
    accuracy = (correct / checked * 100) if checked else 0
    completion = (answered / total * 100) if total else 0

    rows = [
        (app.t("total_questions"), str(total)),
        (app.t("answered"), str(answered)),
        (app.t("unanswered"), str(total - answered)),
        (app.t("completion"), f"{completion:.1f}%"),
        (app.t("correct_word"), str(correct)),
        (app.t("incorrect_word"), str(incorrect)),
        (app.t("performance"), f"{accuracy:.1f}%"),
    ]
    for row, (label, value) in enumerate(rows):
        ctk.CTkLabel(
            frame,
            text=label,
            anchor="w",
            font=ctk.CTkFont(family=FONT, size=12, weight="bold"),
            text_color=COLORS["muted"],
        ).grid(row=row, column=0, sticky="w", pady=4)
        ctk.CTkLabel(
            frame,
            text=value,
            anchor="e",
            font=ctk.CTkFont(family=FONT, size=12),
        ).grid(row=row, column=1, sticky="e", pady=4)

    frame.columnconfigure(0, weight=1)
    frame.columnconfigure(1, weight=1)

    ctk.CTkButton(
        frame,
        text=app.t("show_unanswered"),
        command=lambda: (dialog.destroy(), open_unanswered(app)),
    ).grid(row=len(rows), column=0, columnspan=2, pady=(14, 0))


def open_ai_help(app: "StudyApp"):
    dialog = ctk.CTkToplevel(app.root)
    dialog.title(app.t("ai_help_title"))
    dialog.geometry("620x420")
    dialog.transient(app.root)
    dialog.grab_set()

    frame = ctk.CTkFrame(dialog, corner_radius=0)
    frame.pack(fill="both", expand=True, padx=16, pady=16)

    ctk.CTkLabel(
        frame,
        text=app.t("ai_help_title"),
        font=ctk.CTkFont(family=FONT, size=14, weight="bold"),
    ).pack(anchor="w", pady=(0, 8))

    body = ctk.CTkTextbox(
        frame,
        font=ctk.CTkFont(family=FONT, size=11),
        wrap="word",
        border_width=0,
        corner_radius=8,
        fg_color=COLORS["ai_bg"],
    )
    body.pack(fill="both", expand=True, pady=(0, 12))
    body.insert("0.0", app.t("ai_help_body"))
    body.configure(state="disabled")

    buttons = ctk.CTkFrame(frame, fg_color="transparent", corner_radius=0)
    buttons.pack(fill="x")

    def test():
        ok, detail = app.test_ai_connection()
        if ok:
            messagebox.showinfo(
                app.t("ai_help_title"), app.t("ai_help_ok", model=detail), parent=dialog
            )
        else:
            messagebox.showwarning(
                app.t("ai_help_title"), app.t("ai_help_fail"), parent=dialog
            )

    ctk.CTkButton(buttons, text=app.t("ai_help_test"), command=test).pack(side="right")
    ctk.CTkButton(
        buttons,
        text=app.t("close"),
        command=dialog.destroy,
        width=100,
        fg_color="transparent",
        border_width=1,
        text_color=("gray20", "gray80"),
        border_color=("gray60", "gray40"),
    ).pack(side="right", padx=(0, 8))


def open_ai_settings(app: "StudyApp"):
    dialog = ctk.CTkToplevel(app.root)
    dialog.title(app.t("settings_title"))
    dialog.geometry("500x560")
    dialog.transient(app.root)
    dialog.grab_set()

    frame = ctk.CTkFrame(dialog, corner_radius=0)
    frame.pack(fill="both", expand=True, padx=18, pady=18)

    model_conf = app.settings.section("model")
    entries = {}

    row = 0
    for key, label_key in (("chat_model", "settings_model"), ("embedding_model", "settings_embedding")):
        ctk.CTkLabel(
            frame,
            text=app.t(label_key),
            anchor="w",
            font=ctk.CTkFont(family=FONT, size=11, weight="bold"),
            text_color=COLORS["muted"],
        ).grid(row=row, column=0, sticky="w", pady=(8, 2))
        entry = ctk.CTkEntry(frame, width=420, font=ctk.CTkFont(family=FONT, size=11))
        entry.insert(0, str(model_conf.get(key, "")))
        entry.grid(row=row + 1, column=0, sticky="w", pady=(0, 4))
        entries[key] = entry
        row += 2

    for label_key, current, key in (
        ("settings_temperature", model_conf.get("temperature", 0.2), "temperature"),
        ("settings_topk", app.settings.get("rag.top_k", 6), "top_k"),
    ):
        ctk.CTkLabel(
            frame,
            text=app.t(label_key),
            anchor="w",
            font=ctk.CTkFont(family=FONT, size=11, weight="bold"),
            text_color=COLORS["muted"],
        ).grid(row=row, column=0, sticky="w", pady=(8, 2))
        entry = ctk.CTkEntry(frame, width=140, font=ctk.CTkFont(family=FONT, size=11))
        entry.insert(0, str(current))
        entry.grid(row=row + 1, column=0, sticky="w", pady=(0, 4))
        entries[key] = entry
        row += 2

    ctk.CTkLabel(
        frame,
        text=app.t("settings_translation"),
        anchor="w",
        font=ctk.CTkFont(family=FONT, size=11, weight="bold"),
        text_color=COLORS["muted"],
    ).grid(row=row, column=0, sticky="w", pady=(12, 2))
    row += 1

    use_local = ctk.BooleanVar(value=bool(app.settings.get("translation.use_local_llm", True)))
    smart_terms = ctk.BooleanVar(value=bool(app.settings.get("translation.smart_terms", True)))
    auto_translate = ctk.BooleanVar(value=bool(app.settings.get("translation.auto", True)))
    use_cache = ctk.BooleanVar(value=bool(app.settings.get("cag.enabled", True)))

    for var, key in (
        (use_local, "settings_use_local"),
        (smart_terms, "settings_smart_terms"),
        (auto_translate, "settings_auto_translate"),
        (use_cache, "settings_cache"),
    ):
        ctk.CTkCheckBox(frame, text=app.t(key), variable=var).grid(
            row=row, column=0, sticky="w", pady=3
        )
        row += 1

    def save():
        try:
            app.settings.set("model.chat_model", entries["chat_model"].get().strip())
            app.settings.set(
                "model.embedding_model", entries["embedding_model"].get().strip()
            )
            app.settings.set("model.temperature", float(entries["temperature"].get() or 0.2))
            app.settings.set("rag.top_k", int(entries["top_k"].get() or 6))
            app.settings.set("cag.enabled", bool(use_cache.get()))
            app.settings.set("translation.use_local_llm", bool(use_local.get()))
            app.settings.set("translation.smart_terms", bool(smart_terms.get()))
            app.settings.set("translation.auto", bool(auto_translate.get()))
            app.settings.save_local()
            app.sync_pipeline_settings()
            messagebox.showinfo(app.t("ok"), app.t("settings_saved"), parent=dialog)
            dialog.destroy()
        except Exception as error:
            messagebox.showerror(app.t("error"), str(error), parent=dialog)

    buttons = ctk.CTkFrame(frame, fg_color="transparent", corner_radius=0)
    buttons.grid(row=row, column=0, sticky="e", pady=(14, 0))
    ctk.CTkButton(buttons, text=app.t("save"), command=save, width=110).pack(side="right")
    ctk.CTkButton(
        buttons,
        text=app.t("cancel"),
        command=dialog.destroy,
        width=110,
        fg_color="transparent",
        border_width=1,
        text_color=("gray20", "gray80"),
        border_color=("gray60", "gray40"),
    ).pack(side="right", padx=(0, 8))


def edit_answer(app: "StudyApp"):
    if not app.questions:
        return
    question = app.questions[app.current_question_index]
    new_answer = simpledialog.askstring(
        app.t("edit_answer_title"),
        app.t("edit_answer_prompt", a=question.correct_answer),
        initialvalue=question.correct_answer or "A",
        parent=app.root,
    )
    if new_answer and new_answer.upper() in ("A", "B", "C", "D"):
        app.update_correct_answer(new_answer.upper())
    elif new_answer:
        messagebox.showerror(app.t("error"), app.t("edit_answer_invalid"))


def edit_explanation(app: "StudyApp"):
    if not app.questions:
        return
    question = app.questions[app.current_question_index]

    dialog = ctk.CTkToplevel(app.root)
    dialog.title(app.t("edit_explanation_title"))
    dialog.geometry("660x480")
    dialog.transient(app.root)
    dialog.grab_set()

    frame = ctk.CTkFrame(dialog, corner_radius=0)
    frame.pack(fill="both", expand=True, padx=16, pady=16)

    ctk.CTkLabel(
        frame,
        text=app.t("edit_explanation_label"),
        font=ctk.CTkFont(family=FONT, size=12, weight="bold"),
    ).pack(anchor="w")

    text = ctk.CTkTextbox(
        frame, font=ctk.CTkFont(family=FONT, size=11), wrap="word", corner_radius=8
    )
    text.pack(fill="both", expand=True, pady=(8, 12))
    text.insert("0.0", question.explanation or "")

    buttons = ctk.CTkFrame(frame, fg_color="transparent", corner_radius=0)
    buttons.pack(fill="x")

    def save():
        app.update_explanation(text.get("0.0", "end").strip())
        dialog.destroy()

    ctk.CTkButton(buttons, text=app.t("save"), command=save).pack(side="right")
    ctk.CTkButton(
        buttons,
        text=app.t("cancel"),
        command=dialog.destroy,
        width=110,
        fg_color="transparent",
        border_width=1,
        text_color=("gray20", "gray80"),
        border_color=("gray60", "gray40"),
    ).pack(side="right", padx=(0, 8))


def manual_ingest(app: "StudyApp"):
    messagebox.showinfo(
        app.t("menu_ai"),
        "Use os pipelines:\n"
        "python -m pipeline.extract_documents\n"
        "python -m pipeline.build_vectorstore\n"
        "python -m pipeline.build_kgraph\n"
        "python -m pipeline.precompute_cache",
    )
