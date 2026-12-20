from __future__ import annotations

import hashlib
import json
import re
import threading
import time
from dataclasses import dataclass, field
from typing import TYPE_CHECKING, Any, Callable, Dict, List, Optional

from core.config import Settings
from core.models import Question, RetrievalResult

if TYPE_CHECKING:
    from ai.ollama_client import OllamaClient

try:
    from deep_translator import GoogleTranslator
except Exception:
    GoogleTranslator = None

GOOGLE_MAX_RPS = 4.0
_GOOGLE_SLOTS = {"lock": threading.Lock(), "next_at": 0.0}

BACKTICK_RE = re.compile(r"`([^`]+)`")
PATH_RE = re.compile(
    r"(?<![\w])(/(?:etc|var|usr|opt|home|root|tmp|srv|run|proc|sys|boot)/[A-Za-z0-9_./-]{2,})"
)
ACRONYM_RE = re.compile(r"\b([A-Z][A-Z0-9]{1,9})\b")
PACKAGE_RE = re.compile(r"\b([a-z][a-z0-9]*(?:[-_.][a-z0-9]+){1,6})\b")

TARGET_NAMES = {"pt": "Portuguese (Brazil)", "en": "English"}

TRANSLATION_SYSTEM_PROMPT = (
    "You translate IT certification question fields with high fidelity. "
    "Always answer with a single JSON object with exactly the same keys and "
    "structure as the input, no markdown, no commentary.\n"
    "Rules:\n"
    "1. Translate every natural-language sentence fully and precisely.\n"
    "2. NEVER translate or alter shell commands, package names, file paths, "
    "service names, product names, acronyms or code snippets.\n"
    "3. Keep backticks, quotes and formatting intact.\n"
    "4. Terms listed under PROTECTED TERMS must appear unchanged in the output.\n"
    "5. When TERMINOLOGY CONTEXT is provided, follow the official wording from "
    "the documentation."
)


@dataclass
class TranslationContext:
    pieces: Dict[str, Any] = field(default_factory=dict)
    terms: List[str] = field(default_factory=list)
    terminology: List[str] = field(default_factory=list)
    facts: List[str] = field(default_factory=list)
    retrieval: Optional[RetrievalResult] = None


class TranslationService:
    def __init__(
        self,
        settings: Optional[Settings] = None,
        client: Optional["OllamaClient"] = None,
        retriever: Any = None,
    ):
        self.settings = settings or Settings.load()
        self.client = client
        self.retriever = retriever
        self._lock = threading.Lock()
        self.cache_path = self.settings.path("translation.cache")
        self._cache: Dict[str, Any] = self._load_cache()

    def _load_cache(self) -> dict:
        try:
            if self.cache_path.exists():
                return json.loads(self.cache_path.read_text(encoding="utf-8"))
        except (OSError, ValueError):
            pass
        return {}

    def _save_cache(self) -> None:
        try:
            self.cache_path.parent.mkdir(parents=True, exist_ok=True)
            self.cache_path.write_text(
                json.dumps(self._cache, ensure_ascii=False), encoding="utf-8"
            )
        except OSError:
            pass

    @staticmethod
    def _fingerprint(question: Question) -> str:
        raw = question.text_en
        raw += "".join(
            f"{letter}{alt.text}"
            for letter, alt in sorted(question.alternatives.items())
        )
        raw += question.explanation or ""
        return hashlib.md5(raw.encode("utf-8")).hexdigest()

    def cached(self, question: Question, target: str) -> Optional[dict]:
        entry = self._cache.get(str(question.id), {}).get(target)
        if entry and entry.get("fingerprint") == self._fingerprint(question):
            return dict(entry)
        return None

    def translate_async(
        self,
        question: Question,
        target: str,
        on_done: Callable[[dict], None],
        on_error: Callable[[Exception], None],
        force: bool = False,
    ) -> None:
        threading.Thread(
            target=self._run,
            args=(question, target, on_done, on_error, force),
            daemon=True,
        ).start()

    def _run(
        self,
        question: Question,
        target: str,
        on_done: Callable[[dict], None],
        on_error: Callable[[Exception], None],
        force: bool,
    ) -> None:
        try:
            on_done(self.translate(question, target, force=force))
        except Exception as error:
            on_error(error)

    def prepare(self, question: Question, target: str) -> TranslationContext:
        pieces = self._pieces(question, target)
        context = TranslationContext(pieces=pieces)
        if not pieces:
            return context
        query = question.text_en
        query += " " + " ".join(alt.text for alt in question.alternatives.values())
        if self.retriever is None:
            context.terms = self._fallback_terms(query)
            return context
        try:
            retrieval = self.retriever.retrieve(question, use_cache=True)
        except Exception as error:
            print(f"[traducao] recuperação indisponível: {error}")
            context.terms = self._fallback_terms(query)
            return context
        context.retrieval = retrieval
        terms: set = set(self._fallback_terms(query))
        graph = getattr(self.retriever, "graph", None)
        if graph is not None:
            try:
                terms.update(graph.find_entities(query))
            except Exception:
                pass
        if retrieval.graph_facts:
            context.facts = list(retrieval.graph_facts)[:8]
        context.terms = sorted(terms, key=len, reverse=True)[:40]
        context.terminology = self._terminology(retrieval, context.terms)
        return context

    @staticmethod
    def _fallback_terms(query: str) -> List[str]:
        terms: set = set()
        terms.update(BACKTICK_RE.findall(query))
        terms.update(PATH_RE.findall(query))
        terms.update(ACRONYM_RE.findall(query))
        terms.update(PACKAGE_RE.findall(query))
        return sorted(terms, key=len, reverse=True)[:40]

    @staticmethod
    def _terminology(retrieval: RetrievalResult, terms: List[str]) -> List[str]:
        if not terms or not retrieval.chunks:
            return []
        lowered = [term.lower() for term in terms]
        lines: List[str] = []
        seen: set = set()
        for chunk in retrieval.chunks:
            text = str(chunk.get("text", ""))
            for sentence in re.split(r"(?<=[.!?])\s+|\n+", text):
                sentence = sentence.strip()
                if not 30 <= len(sentence) <= 300:
                    continue
                fragment = sentence.lower()
                if not any(term in fragment for term in lowered):
                    continue
                if sentence in seen:
                    continue
                seen.add(sentence)
                lines.append(sentence[:220])
                if len(lines) >= 6:
                    return lines
        return lines

    def translate(self, question: Question, target: str, force: bool = False) -> dict:
        if not force:
            hit = self.cached(question, target)
            if hit:
                return hit
        context = self.prepare(question, target)
        if not context.pieces:
            return self._payload(question, target, "google", {})
        result: Dict[str, Any] = {}
        provider = "local"
        if self._local_ready():
            try:
                result = self._translate_local(context, target)
            except Exception as error:
                print(f"[traducao] llm local falhou: {error}")
                result = {}
        else:
            provider = "google"
        if not result and provider == "local":
            provider = "google"
        if provider == "google":
            result = self._translate_google(context.pieces, target)
        payload = self._payload(question, target, provider, result)
        with self._lock:
            self._cache.setdefault(str(question.id), {})[target] = payload
            self._save_cache()
        return payload

    @staticmethod
    def _payload(
        question: Question, target: str, provider: str, result: dict
    ) -> dict:
        pieces = TranslationService._pieces(question, target)
        return {
            "fingerprint": TranslationService._fingerprint(question),
            "target": target,
            "provider": provider,
            "statement": result.get("statement", pieces.get("statement", "")),
            "alternatives": result.get(
                "alternatives", pieces.get("alternatives", {})
            ),
            "explanation": result.get(
                "explanation", pieces.get("explanation", "")
            ),
        }

    @staticmethod
    def _pieces(question: Question, target: str) -> dict:
        pieces: Dict[str, Any] = {}
        if target == "pt":
            pieces["statement"] = question.text_en
            pieces["alternatives"] = {
                letter: alt.text
                for letter, alt in question.alternatives.items()
            }
        elif question.explanation:
            pieces["explanation"] = question.explanation
        return pieces

    def _local_ready(self) -> bool:
        if not self.settings.get("translation.use_local_llm", True):
            return False
        if not self.settings.get("model.enabled", True):
            return False
        if self.client is None:
            return False
        try:
            if not self.client.is_available():
                return False
            return self.client.has_model(self.settings.get("model.chat_model", ""))
        except Exception:
            return False

    def _translate_local(self, context: TranslationContext, target: str) -> dict:
        assert self.client is not None
        user_content = build_translation_user_message(context, target)
        messages = [
            {"role": "system", "content": TRANSLATION_SYSTEM_PROMPT},
            {"role": "user", "content": user_content},
        ]
        text = self.client.chat(
            messages,
            temperature=0.1,
            top_p=0.9,
            num_ctx=4096,
            max_tokens=1600,
        )
        result = self._parse_json(text)
        missing = self._missing_terms(result, context.pieces, context.terms)
        if missing:
            retry_messages = [
                {"role": "system", "content": TRANSLATION_SYSTEM_PROMPT},
                {
                    "role": "user",
                    "content": user_content
                    + "\n\nSTRICT REQUIREMENT: these terms MUST appear "
                    "unchanged in the output: "
                    + ", ".join(missing),
                },
            ]
            retry_text = self.client.chat(
                retry_messages,
                temperature=0.0,
                top_p=0.9,
                num_ctx=4096,
                max_tokens=1600,
            )
            retry_result = self._parse_json(retry_text)
            if not self._missing_terms(retry_result, context.pieces, context.terms):
                result = retry_result
        return result

    @staticmethod
    def _missing_terms(result: dict, pieces: dict, terms: List[str]) -> List[str]:
        if not terms:
            return []
        translated_values: List[str] = []
        if result.get("statement"):
            translated_values.append(result["statement"])
        translated_values.extend(str(v) for v in result.get("alternatives", {}).values())
        if not translated_values:
            return []
        missing = []
        for term in terms:
            source_hit = any(
                term.lower() in str(value).lower()
                for value in list(pieces.get("alternatives", {}).values())
                + [str(pieces.get("statement", ""))]
            )
            if not source_hit:
                continue
            if not any(term.lower() in value.lower() for value in translated_values):
                missing.append(term)
        return missing

    @staticmethod
    def _parse_json(text: str) -> dict:
        start = text.find("{")
        end = text.rfind("}")
        if start == -1 or end <= start:
            return {}
        try:
            data = json.loads(text[start : end + 1])
        except ValueError:
            return {}
        result: Dict[str, Any] = {}
        if isinstance(data.get("statement"), str):
            result["statement"] = data["statement"]
        if isinstance(data.get("alternatives"), dict):
            result["alternatives"] = {
                str(key).upper(): str(value)
                for key, value in data["alternatives"].items()
            }
        if isinstance(data.get("explanation"), str):
            result["explanation"] = data["explanation"]
        return result

    def _translate_google(self, pieces: dict, target: str) -> dict:
        if GoogleTranslator is None:
            raise RuntimeError("deep-translator nao instalado")
        translator = GoogleTranslator(source="auto", target=target)
        result: Dict[str, Any] = {}
        statement = pieces.get("statement")
        if statement:
            result["statement"] = self._google_call(translator, statement[:4500])
        alternatives = pieces.get("alternatives")
        if alternatives:
            result["alternatives"] = {
                letter: self._google_call(translator, text[:1500])
                for letter, text in alternatives.items()
            }
        explanation = pieces.get("explanation")
        if explanation:
            result["explanation"] = self._google_call(translator, explanation[:4500])
        return result

    @classmethod
    def _google_call(cls, translator, text: str) -> str:
        last_error: Optional[Exception] = None
        for attempt in range(3):
            cls._wait_google_slot()
            try:
                return translator.translate(text)
            except Exception as error:
                last_error = error
                time.sleep(1.5 * (attempt + 1))
        raise last_error if last_error else RuntimeError("falha na tradução Google")

    @classmethod
    def _wait_google_slot(cls) -> None:
        with _GOOGLE_SLOTS["lock"]:
            now = time.monotonic()
            wait = _GOOGLE_SLOTS["next_at"] - now
            _GOOGLE_SLOTS["next_at"] = max(now, _GOOGLE_SLOTS["next_at"]) + (
                1.0 / GOOGLE_MAX_RPS
            )
        if wait > 0:
            time.sleep(wait)


def build_translation_user_message(context: TranslationContext, target: str) -> str:
    parts = [f"TARGET LANGUAGE: {TARGET_NAMES.get(target, target)}"]
    if context.terms:
        parts.append("PROTECTED TERMS (never translate): " + ", ".join(context.terms))
    if context.terminology:
        parts.append(
            "TERMINOLOGY CONTEXT (official documentation):\n"
            + "\n".join(f"- {line}" for line in context.terminology)
        )
    if context.facts:
        parts.append(
            "KNOWLEDGE GRAPH FACTS:\n" + "\n".join(f"- {fact}" for fact in context.facts)
        )
    parts.append(json.dumps(context.pieces, ensure_ascii=False, indent=1))
    return "\n\n".join(parts)
