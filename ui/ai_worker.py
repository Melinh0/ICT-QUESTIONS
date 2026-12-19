from __future__ import annotations

import queue
import threading
from typing import Any, Dict, List, Optional

from core.models import Question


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
        threading.Thread(
            target=self._run,
            args=(question, task, user_message, history, language),
            daemon=True,
        ).start()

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
        except Exception as error:
            self.queue.put(("ai", {"type": "error", "text": str(error)}))
        finally:
            self.active = False
