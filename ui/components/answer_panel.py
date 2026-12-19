from __future__ import annotations

from typing import Callable, Sequence, Tuple

import customtkinter as ctk

from ui.theme import COLORS, FONT
from ui.components.details_panel import DetailsPanel


class AnswerPanel(ctk.CTkFrame):
    def __init__(self, parent, t: Callable[..., str], tab_names: Sequence[str]):
        super().__init__(parent, corner_radius=12)
        self.t = t
        self.tabview = ctk.CTkTabview(self, corner_radius=8)
        self.tabview.pack(fill="both", expand=True, padx=8, pady=8)

        self.tab_explanation = self.tabview.add(tab_names[0])
        self.tab_details = self.tabview.add(tab_names[1])

        self.verdict_label = ctk.CTkLabel(
            self.tab_explanation,
            text="",
            font=ctk.CTkFont(family=FONT, size=15, weight="bold"),
        )
        self.verdict_label.pack(anchor="w", padx=18, pady=(14, 4))

        self.answer_line = ctk.CTkLabel(
            self.tab_explanation,
            text="",
            font=ctk.CTkFont(family=FONT, size=11),
        )
        self.answer_line.pack(anchor="w", padx=18, pady=(0, 10))

        self.section_answer = ctk.CTkLabel(
            self.tab_explanation,
            text=t("explanation"),
            font=ctk.CTkFont(family=FONT, size=10, weight="bold"),
            text_color=COLORS["muted"],
        )
        self.section_answer.pack(anchor="w", padx=18, pady=(0, 6))

        wrap = ctk.CTkFrame(self.tab_explanation, fg_color="transparent", corner_radius=0)
        wrap.pack(fill="both", expand=True, padx=18, pady=(0, 16))

        self.answer_text = ctk.CTkTextbox(
            wrap,
            font=ctk.CTkFont(family=FONT, size=11),
            wrap="word",
            border_width=0,
            corner_radius=0,
        )
        self.answer_text.pack(side="left", fill="both", expand=True)
        scroll = ctk.CTkScrollbar(wrap, command=self.answer_text._textbox.yview)
        scroll.pack(side="right", fill="y")
        self.answer_text._textbox.configure(yscrollcommand=scroll.set)
        self.answer_text.configure(state="disabled")

        self.details = DetailsPanel(self.tab_details, t)

    @staticmethod
    def _set_text(widget: ctk.CTkTextbox, content: str):
        widget.configure(state="normal")
        widget.delete("0.0", "end")
        widget.insert("0.0", content)
        widget.configure(state="disabled")

    def set_verdict(self, text: str, color):
        self.verdict_label.configure(text=text, text_color=color)

    def set_line(self, text: str):
        self.answer_line.configure(text=text)

    def set_explanation(self, text: str):
        self._set_text(self.answer_text, text)

    def set_tab_names(self, names: Sequence[str]):
        try:
            self.tabview._segmented_button.configure(values=list(names))
            self.tabview._segmented_button.set(names[0])
        except Exception:
            pass

    def update_language(self, t: Callable[..., str]):
        self.t = t
        self.section_answer.configure(text=t("explanation"))
        self.details.update_language(t)
