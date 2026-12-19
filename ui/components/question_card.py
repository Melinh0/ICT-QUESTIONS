from __future__ import annotations

from typing import Callable, Dict, Optional

import customtkinter as ctk

from ui.theme import COLORS, FONT


class QuestionCard(ctk.CTkFrame):
    def __init__(
        self,
        parent,
        t: Callable[..., str],
        on_select: Callable[[str], None],
        on_translate: Callable[[], None],
        on_revert: Callable[[], None],
    ):
        super().__init__(parent, corner_radius=12)
        self.t = t
        self.on_select = on_select
        self.on_translate = on_translate
        self.on_revert = on_revert
        self.rows: Dict[str, dict] = {}
        self.selected = ""
        self.correct: Optional[str] = None
        self.revealed = False
        self._build()

    def _build(self):
        header = ctk.CTkFrame(self, fg_color="transparent", corner_radius=0)
        header.pack(fill="x", padx=20, pady=(16, 6))

        self.section_label = ctk.CTkLabel(
            header,
            text=self.t("statement"),
            font=ctk.CTkFont(family=FONT, size=10, weight="bold"),
            text_color=COLORS["muted"],
        )
        self.section_label.pack(side="left")

        self.badge_label = ctk.CTkLabel(
            header,
            text="",
            font=ctk.CTkFont(family=FONT, size=10),
            text_color=COLORS["selected_badge"],
        )
        self.badge_label.pack(side="right", padx=(12, 0))

        self.revert_btn = ctk.CTkButton(
            header,
            text=self.t("original"),
            command=self.on_revert,
            width=90,
            height=26,
            font=ctk.CTkFont(family=FONT, size=10),
            fg_color="transparent",
            border_width=1,
            text_color=("gray20", "gray80"),
            border_color=("gray60", "gray40"),
        )
        self.revert_btn.pack(side="right")

        self.translate_btn = ctk.CTkButton(
            header,
            text=self.t("translate"),
            command=self.on_translate,
            width=110,
            height=26,
            font=ctk.CTkFont(family=FONT, size=10),
            fg_color="transparent",
            border_width=1,
            text_color=("gray20", "gray80"),
            border_color=("gray60", "gray40"),
        )
        self.translate_btn.pack(side="right", padx=(0, 8))

        wrap = ctk.CTkFrame(self, fg_color="transparent", corner_radius=0)
        wrap.pack(fill="both", expand=True, padx=20, pady=(0, 12))

        self.statement = ctk.CTkTextbox(
            wrap,
            font=ctk.CTkFont(family=FONT, size=14),
            wrap="word",
            border_width=0,
            corner_radius=0,
            height=110,
        )
        self.statement.pack(side="left", fill="both", expand=True)
        scroll = ctk.CTkScrollbar(wrap, command=self.statement._textbox.yview)
        scroll.pack(side="right", fill="y")
        self.statement._textbox.configure(yscrollcommand=scroll.set)
        self.statement.configure(state="disabled")

        self.alternatives_label = ctk.CTkLabel(
            self,
            text=self.t("alternatives"),
            font=ctk.CTkFont(family=FONT, size=10, weight="bold"),
            text_color=COLORS["muted"],
        )
        self.alternatives_label.pack(anchor="w", padx=20, pady=(0, 8))

        for index in range(4):
            self._add_row(index)

    def _add_row(self, index: int):
        letter = chr(65 + index)
        row = ctk.CTkFrame(
            self,
            corner_radius=8,
            fg_color=COLORS["default_row"],
            border_width=1,
            border_color=("gray80", "gray25"),
        )
        row.pack(fill="x", padx=20, pady=3)

        badge = ctk.CTkLabel(
            row,
            text=letter,
            width=34,
            font=ctk.CTkFont(family=FONT, size=12, weight="bold"),
            fg_color=COLORS["default_badge"],
            corner_radius=6,
        )
        badge.pack(side="left", padx=(10, 12), pady=8)

        label = ctk.CTkLabel(
            row,
            text="",
            anchor="w",
            justify="left",
            font=ctk.CTkFont(family=FONT, size=12),
            wraplength=680,
        )
        label.pack(side="left", fill="both", expand=True, pady=8, padx=(0, 12))

        for widget in (row, badge, label):
            widget.bind("<Button-1>", lambda _event, item=letter: self.on_select(item))
            widget.bind("<Enter>", lambda _event, item=letter: self._hover(item, True))
            widget.bind("<Leave>", lambda _event, item=letter: self._hover(item, False))

        self.rows[letter] = {"frame": row, "badge": badge, "label": label}

    def _hover(self, letter: str, entering: bool):
        if self.revealed or letter == self.selected:
            return
        row = self.rows[letter]
        row["frame"].configure(
            fg_color=COLORS["hover_row"] if entering else COLORS["default_row"]
        )
        row["badge"].configure(
            fg_color=COLORS["hover_badge"] if entering else COLORS["default_badge"]
        )

    def set_statement(self, text: str):
        self.statement.configure(state="normal")
        self.statement.delete("0.0", "end")
        self.statement.insert("0.0", text)
        self.statement.configure(state="disabled")

    def set_alternatives(self, texts: Dict[str, str]):
        for letter, row in self.rows.items():
            row["label"].configure(text=texts.get(letter, ""))

    def set_selected(self, letter: str):
        self.selected = letter
        self._style_rows()

    def apply_reveal(self, revealed: bool, correct: Optional[str]):
        self.revealed = revealed
        self.correct = correct
        self._style_rows()

    def _style_rows(self):
        for letter, row in self.rows.items():
            row_color = COLORS["default_row"]
            badge_color = COLORS["default_badge"]
            if self.revealed:
                if letter == self.correct:
                    row_color = COLORS["correct_bg"]
                    badge_color = COLORS["correct"]
                elif letter == self.selected:
                    row_color = COLORS["wrong_bg"]
                    badge_color = COLORS["wrong"]
            elif letter == self.selected:
                row_color = COLORS["selected"]
                badge_color = COLORS["selected_badge"]
            row["frame"].configure(fg_color=row_color)
            row["badge"].configure(fg_color=badge_color)

    def set_translation_status(self, text: str, busy: bool):
        self.badge_label.configure(text=text)
        self.translate_btn.configure(state="disabled" if busy else "normal")

    def set_revert_enabled(self, enabled: bool):
        self.revert_btn.configure(state="normal" if enabled else "disabled")

    def update_language(self, t: Callable[..., str]):
        self.t = t
        self.section_label.configure(text=t("statement"))
        self.alternatives_label.configure(text=t("alternatives"))
        self.translate_btn.configure(text=t("translate"))
        self.revert_btn.configure(text=t("original"))
