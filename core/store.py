from __future__ import annotations

import json
from datetime import datetime
from pathlib import Path
from typing import Dict, List, Optional, Tuple

from .config import Settings
from .models import Alternative, Question

class QuestionStore:
    def __init__(self, settings: Optional[Settings] = None):
        self.settings = settings or Settings.load()
        self.questions_path: Path = self.settings.path("data.questions")
        self.backup_path: Path = self.settings.path("data.backup")
        self.questions: List[Question] = []
        self.original: List[Question] = []

    def load(self) -> List[Question]:
        if not self.questions_path.exists():
            raise FileNotFoundError(f"Arquivo de questões não encontrado: {self.questions_path}")

        with open(self.questions_path, "r", encoding="utf-8") as handle:
            data = json.load(handle)

        questions = self._extract(data)
        if not questions:
            raise ValueError("Nenhuma questão encontrada no arquivo de dados")

        self.questions = questions
        self.original = self._extract(data)
        return questions

    def _extract(self, data: list) -> List[Question]:
        questions: Dict[int, Question] = {}

        for item in data:
            if item.get("model") != "questions.Question":
                continue
            fields = item.get("fields", {})
            questions[item["pk"]] = Question(
                id=item["pk"],
                text_en=fields.get("text", ""),
                explanation=fields.get("explicacao", "") or "",
                level=fields.get("level", ""),
                track=fields.get("track", ""),
                has_answer=bool(fields.get("has_answer")),
                has_multiple_answers=bool(fields.get("has_multiple_answers")),
                weight=str(fields.get("weight", "1.00")),
            )

        for item in data:
            if item.get("model") != "alternatives.Alternative":
                continue
            fields = item.get("fields", {})
            qid = fields.get("question")
            if qid not in questions:
                continue
            question = questions[qid]
            letter = chr(65 + len(question.alternatives))
            is_correct = bool(fields.get("is_correct"))
            question.alternatives[letter] = Alternative(
                letter=letter, text=fields.get("text", ""), is_correct=is_correct
            )
            if is_correct and question.correct_answer is None:
                question.correct_answer = letter
            elif is_correct:
                print(
                    f"[store] aviso: questão {qid} tem múltiplas alternativas "
                    f"corretas; mantendo '{question.correct_answer}'"
                )

        return [questions[key] for key in sorted(questions)]

    def backup_exists(self) -> bool:
        return self.backup_path.exists()

    def save_backup(
        self,
        user_answers: Dict[int, str],
        performance: Dict[str, int],
        theme: str,
        language: Optional[str] = None,
    ) -> bool:
        try:
            self.backup_path.parent.mkdir(parents=True, exist_ok=True)
            backup_data = {
                "timestamp": datetime.now().isoformat(),
                "theme": theme,
                "language": language,
                "user_answers": {str(k): v for k, v in user_answers.items()},
                "performance": performance,
                "questions_modified": [],
            }

            for index, question in enumerate(self.questions):
                original = next(
                    (q for q in self.original if q.id == question.id), None
                )
                original_answer = original.correct_answer if original else None
                original_explanation = original.explanation if original else ""
                user_answered = index in user_answers
                user_answer = user_answers.get(index)

                modified = {
                    "id": question.id,
                    "index": index,
                    "original_correct_answer": original_answer,
                    "current_correct_answer": question.correct_answer,
                    "explanation_pt": question.explanation,
                    "user_answered": user_answered,
                    "was_checked": bool(question.checked),
                    "user_answer": user_answer,
                }

                if original:
                    modified["original_explanation"] = original_explanation

                if (
                    question.correct_answer != original_answer
                    or question.explanation != original_explanation
                    or user_answered
                ):
                    backup_data["questions_modified"].append(modified)

            with open(self.backup_path, "w", encoding="utf-8") as handle:
                json.dump(backup_data, handle, ensure_ascii=False, indent=2)
            return True
        except Exception as error:
            print(f"[store] erro ao salvar backup: {error}")
            return False

    def load_backup(self) -> Tuple[str, Dict[int, str], Dict[str, int]]:
        theme, answers, performance = "dark", {}, {"correct": 0, "incorrect": 0}
        language = "english"

        try:
            if not self.backup_path.exists():
                print("[store] backup não encontrado; começando do zero")
                return theme, answers, performance, language

            with open(self.backup_path, "r", encoding="utf-8") as handle:
                data = json.load(handle)

            if data.get("theme") in ("dark", "light"):
                theme = data["theme"]
            if data.get("language") in ("english", "portuguese"):
                language = data["language"]

            for key, value in (data.get("user_answers") or {}).items():
                try:
                    answers[int(key)] = value
                except (TypeError, ValueError):
                    continue

            performance = data.get("performance") or performance
            print(f"[store] backup carregado: {len(answers)} questões respondidas")
        except Exception as error:
            print(f"[store] erro ao carregar backup: {error}")

        return theme, answers, performance, language

    def apply_backup(self, data: dict) -> None:
        for modified in data.get("questions_modified", []):
            qid = modified.get("id")
            index = modified.get("index")
            if index is None:
                for position, question in enumerate(self.questions):
                    if question.id == qid:
                        index = position
                        break
            if index is None or index >= len(self.questions):
                continue

            question = self.questions[index]
            if modified.get("current_correct_answer"):
                question.correct_answer = modified["current_correct_answer"]
                question.has_answer = True
            if "explanation_pt" in modified:
                question.explanation = modified["explanation_pt"]

    def recompute_performance(
        self, user_answers: Dict[int, str]
    ) -> Tuple[Dict[str, int], Dict[int, Optional[bool]]]:
        correct = incorrect = 0
        correctness: Dict[int, Optional[bool]] = {}
        for index, answer in user_answers.items():
            key = int(index)
            if key >= len(self.questions):
                continue
            question = self.questions[key]
            is_correct = answer == question.correct_answer
            question.checked = True
            question.was_correct = is_correct
            correctness[key] = is_correct
            correct += 1 if is_correct else 0
            incorrect += 0 if is_correct else 1
        return {"correct": correct, "incorrect": incorrect}, correctness
