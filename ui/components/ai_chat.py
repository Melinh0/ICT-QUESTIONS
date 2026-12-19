from __future__ import annotations

from typing import Callable, List, Optional

import customtkinter as ctk

from ui.theme import COLORS, FONT

QUICK_TASKS = (
    ("explain", "ai_quick_explain"),
    ("correct", "ai_quick_correct"),
    ("wrong", "ai_quick_wrong"),
    ("commands", "ai_quick_command"),
    ("example", "ai_quick_example"),
)


class AIChatPanel(ctk.CTkFrame):
    def __init__(
        self,
        parent,
        t: Callable[..., str],
        on_task: Callable[[str], None],
        on_send: Callable[[], None],
        on_clear: Callable[[], None],
    ):
        super().__init__(parent, corner_radius=12)
        self.t = t
        self.on_task = on_task
        self.on_send = on_send
        self.on_clear = on_clear
        self.quick_buttons: List[ctk.CTkButton] = []
        self._build()

    def _build(self):
        header = ctk.CTkFrame(self, fg_color="transparent", corner_radius=0)
        header.pack(fill="x", padx=16, pady=(14, 6))

        self.title_label = ctk.CTkLabel(
            header,
            text=self.t("ai_panel"),
            font=ctk.CTkFont(family=FONT, size=13, weight="bold"),
        )
        self.title_label.pack(side="left")

        self.status_label = ctk.CTkLabel(
            header,
            text="",
            font=ctk.CTkFont(family=FONT, size=9),
            text_color=COLORS["muted"],
            wraplength=180,
            justify="left",
        )
        self.status_label.pack(side="left", padx=(10, 0))

        self.clear_btn = ctk.CTkButton(
            header,
            text=self.t("ai_clear_chat"),
            command=self.on_clear,
            width=90,
            height=26,
            font=ctk.CTkFont(family=FONT, size=9),
            fg_color="transparent",
            border_width=1,
            text_color=("gray20", "gray80"),
            border_color=("gray60", "gray40"),
        )
        self.clear_btn.pack(side="right")

        quick_wrap = ctk.CTkFrame(self, fg_color="transparent", corner_radius=0)
        quick_wrap.pack(fill="x", padx=16, pady=(0, 8))

        for task, key in QUICK_TASKS:
            button = ctk.CTkButton(
                quick_wrap,
                text=self.t(key),
                command=lambda item=task: self.on_task(item),
                width=150,
                height=28,
                font=ctk.CTkFont(family=FONT, size=10),
                fg_color="transparent",
                border_width=1,
                text_color=("gray20", "gray80"),
                border_color=("gray60", "gray40"),
                anchor="w",
            )
            button.pack(fill="x", pady=2)
            self.quick_buttons.append(button)

        self.output = ctk.CTkTextbox(
            self,
            font=ctk.CTkFont(family=FONT, size=11),
            wrap="word",
            border_width=1,
            corner_radius=8,
            fg_color=COLORS["ai_bg"],
        )
        self.output.pack(fill="both", expand=True, padx=16, pady=(0, 8))
        self.output.configure(state="disabled")

        self.sources_label = ctk.CTkLabel(
            self,
            text=self.t("ai_sources") + ":",
            font=ctk.CTkFont(family=FONT, size=9, weight="bold"),
            text_color=COLORS["muted"],
        )
        self.sources_label.pack(anchor="w", padx=16, pady=(0, 2))

        self.sources_frame = ctk.CTkScrollableFrame(
            self, orientation="horizontal", height=28, corner_radius=6
        )
        self.sources_frame.pack(fill="x", padx=16, pady=(0, 6))

        self.facts_label = ctk.CTkLabel(
            self,
            text=self.t("ai_graph") + ":",
            font=ctk.CTkFont(family=FONT, size=9, weight="bold"),
            text_color=COLORS["muted"],
        )
        self.facts_label.pack(anchor="w", padx=16, pady=(0, 2))

        self.facts_text = ctk.CTkTextbox(
            self,
            font=ctk.CTkFont(family=FONT, size=10),
            wrap="word",
            border_width=0,
            corner_radius=0,
            height=64,
            fg_color=COLORS["ai_bg"],
        )
        self.facts_text.pack(fill="x", padx=16, pady=(0, 8))
        self.facts_text.configure(state="disabled")

        input_row = ctk.CTkFrame(self, fg_color="transparent", corner_radius=0)
        input_row.pack(fill="x", padx=16, pady=(0, 14))

        self.input_entry = ctk.CTkEntry(
            input_row,
            placeholder_text=self.t("ai_placeholder"),
            font=ctk.CTkFont(family=FONT, size=11),
            height=34,
        )
        self.input_entry.pack(side="left", fill="x", expand=True, padx=(0, 8))
        self.input_entry.bind("<Return>", lambda _event: self.on_send())

        self.send_btn = ctk.CTkButton(
            input_row,
            text=self.t("ai_send"),
            command=self.on_send,
            width=100,
            height=34,
            font=ctk.CTkFont(family=FONT, size=12, weight="bold"),
        )
        self.send_btn.pack(side="left")

    @staticmethod
    def _set_text(widget: ctk.CTkTextbox, content: str):
        widget.configure(state="normal")
        widget.delete("0.0", "end")
        widget.insert("0.0", content)
        widget.configure(state="disabled")

    @staticmethod
    def _append(widget: ctk.CTkTextbox, content: str):
        widget.configure(state="normal")
        widget.insert("end", content)
        widget.see("end")
        widget.configure(state="disabled")

    def set_status(self, text: str, kind: str = "muted"):
        colors = {
            "ok": COLORS["correct"],
            "off": COLORS["wrong"],
            "busy": COLORS["busy"],
            "muted": COLORS["muted"],
        }
        self.status_label.configure(text=text, text_color=colors.get(kind, COLORS["muted"]))

    def set_enabled(self, enabled: bool):
        state = "normal" if enabled else "disabled"
        for button in self.quick_buttons:
            button.configure(state=state)
        self.send_btn.configure(state=state)
        self.input_entry.configure(state=state)

    def append_user(self, text: str):
        self._append(self.output, f"❯ {text}\n\n")

    def begin_stream(self):
        self._set_text(self.output, "")

    def stream_delta(self, text: str):
        self._append(self.output, text)

    def set_message(self, text: str):
        self._set_text(self.output, text)

    def set_sources(self, labels: List[str]):
        for child in self.sources_frame.winfo_children():
            child.destroy()
        for label in labels[:6]:
            chip = ctk.CTkButton(
                self.sources_frame,
                text=label,
                width=150,
                height=22,
                font=ctk.CTkFont(family=FONT, size=9),
                fg_color=COLORS["chip"],
                hover_color=COLORS["chip"],
                text_color=("gray20", "gray80"),
                corner_radius=11,
            )
            chip.pack(side="left", padx=(0, 4), pady=2)

    def set_facts(self, lines: List[str]):
        self._set_text(self.facts_text, "\n".join(f"- {line}" for line in lines))

    def clear_history(self):
        self._set_text(self.output, "")
        self.set_sources([])
        self._set_text(self.facts_text, "")

    def take_input(self) -> str:
        text = self.input_entry.get().strip()
        self.input_entry.delete(0, "end")
        return text

    def focus_input(self):
        self.input_entry.focus_set()

    def update_language(self, t: Callable[..., str]):
        self.t = t
        self.title_label.configure(text=t("ai_panel"))
        self.clear_btn.configure(text=t("ai_clear_chat"))
        self.sources_label.configure(text=t("ai_sources") + ":")
        self.facts_label.configure(text=t("ai_graph") + ":")
        self.send_btn.configure(text=t("ai_send"))
        self.input_entry.configure(placeholder_text=t("ai_placeholder"))
        for button, (task, key) in zip(self.quick_buttons, QUICK_TASKS):
            button.configure(text=t(key))
