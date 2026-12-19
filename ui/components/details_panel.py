from __future__ import annotations

from typing import Callable, Dict, List

import customtkinter as ctk

from ui.theme import COLORS, FONT

DETAIL_KEYS = (
    "details_id",
    "details_level",
    "details_track",
    "details_answer",
    "details_weight",
    "details_modified",
)


class DetailsPanel(ctk.CTkFrame):
    def __init__(self, parent, t: Callable[..., str]):
        super().__init__(parent, fg_color="transparent", corner_radius=0)
        self.t = t
        self.labels: Dict[str, ctk.CTkLabel] = {}
        self.name_labels: Dict[str, ctk.CTkLabel] = {}
        self._build()

    def _build(self):
        self.title_label = ctk.CTkLabel(
            self,
            text=self.t("details_title"),
            font=ctk.CTkFont(family=FONT, size=10, weight="bold"),
            text_color=COLORS["muted"],
        )
        self.title_label.pack(anchor="w", padx=18, pady=(12, 6))

        grid = ctk.CTkFrame(self, fg_color="transparent", corner_radius=0)
        grid.pack(fill="x", padx=18, pady=(0, 8))

        for row, key in enumerate(DETAIL_KEYS):
            name = ctk.CTkLabel(
                grid,
                text=self.t(key) + ":",
                anchor="w",
                font=ctk.CTkFont(family=FONT, size=11, weight="bold"),
                text_color=COLORS["muted"],
            )
            name.grid(row=row, column=0, sticky="w", padx=(0, 12), pady=3)
            value = ctk.CTkLabel(
                grid,
                text="",
                anchor="w",
                font=ctk.CTkFont(family=FONT, size=11),
            )
            value.grid(row=row, column=1, sticky="w", pady=3)
            self.name_labels[key] = name
            self.labels[key] = value

        self.sources_label = ctk.CTkLabel(
            self,
            text=self.t("details_sources") + ":",
            font=ctk.CTkFont(family=FONT, size=10, weight="bold"),
            text_color=COLORS["muted"],
        )
        self.sources_label.pack(anchor="w", padx=18, pady=(8, 4))

        self.sources_text = ctk.CTkTextbox(
            self,
            font=ctk.CTkFont(family=FONT, size=10),
            wrap="word",
            border_width=0,
            corner_radius=0,
            height=90,
            fg_color=COLORS["ai_bg"],
        )
        self.sources_text.pack(fill="x", padx=18, pady=(0, 8))
        self.sources_text.configure(state="disabled")

        self.entities_label = ctk.CTkLabel(
            self,
            text=self.t("details_entities") + ":",
            font=ctk.CTkFont(family=FONT, size=10, weight="bold"),
            text_color=COLORS["muted"],
        )
        self.entities_label.pack(anchor="w", padx=18, pady=(4, 4))

        self.entities_text = ctk.CTkTextbox(
            self,
            font=ctk.CTkFont(family=FONT, size=10),
            wrap="word",
            border_width=0,
            corner_radius=0,
            height=70,
            fg_color=COLORS["ai_bg"],
        )
        self.entities_text.pack(fill="x", padx=18, pady=(0, 12))
        self.entities_text.configure(state="disabled")

    @staticmethod
    def _set_text(widget: ctk.CTkTextbox, content: str):
        widget.configure(state="normal")
        widget.delete("0.0", "end")
        widget.insert("0.0", content)
        widget.configure(state="disabled")

    def set_values(self, values: Dict[str, str]):
        for key, value in values.items():
            label = self.labels.get(key)
            if label is not None:
                label.configure(text=value)

    def set_sources(self, lines: List[str]):
        self._set_text(self.sources_text, "\n".join(lines) or "-")

    def set_entities(self, lines: List[str]):
        self._set_text(self.entities_text, "\n".join(lines) or "-")

    def update_language(self, t: Callable[..., str]):
        self.t = t
        self.title_label.configure(text=t("details_title"))
        self.sources_label.configure(text=t("details_sources") + ":")
        self.entities_label.configure(text=t("details_entities") + ":")
        for key in DETAIL_KEYS:
            name = self.name_labels.get(key)
            if name is not None:
                name.configure(text=t(key) + ":")
