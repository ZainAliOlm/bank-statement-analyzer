"""Arabic -> English translation with on-disk caching.

Uses the free Google Translate endpoint via `deep-translator` (needs internet).
All results are cached so the same text is never translated twice, which keeps
large statements fast and avoids hammering the translation service.

If the network is unavailable, the original text is returned unchanged so the
program never crashes just because translation failed.
"""

from __future__ import annotations

import json
import os
import re
import threading

# Matches any Arabic character. If a string has none, we skip translation.
_ARABIC_RE = re.compile(r"[\u0600-\u06FF\u0750-\u077F\u08A0-\u08FF\uFB50-\uFDFF\uFE70-\uFEFF]")

_CACHE_LOCK = threading.Lock()


def has_arabic(text: str) -> bool:
    return bool(_ARABIC_RE.search(text or ""))


class Translator:
    """Caching translator. One instance per run."""

    def __init__(self, cache_path: str | None = None, enabled: bool = True):
        self.enabled = enabled
        self.cache_path = cache_path or os.path.join(
            os.path.expanduser("~"), ".bank_analyzer_translation_cache.json"
        )
        self._cache: dict[str, str] = {}
        self._backend = None
        self._backend_failed = False
        self._load_cache()

    def _load_cache(self) -> None:
        try:
            if os.path.exists(self.cache_path):
                with open(self.cache_path, "r", encoding="utf-8") as fh:
                    self._cache = json.load(fh)
        except Exception:
            self._cache = {}

    def save_cache(self) -> None:
        try:
            with _CACHE_LOCK:
                with open(self.cache_path, "w", encoding="utf-8") as fh:
                    json.dump(self._cache, fh, ensure_ascii=False, indent=0)
        except Exception:
            pass

    def _get_backend(self):
        if self._backend is not None or self._backend_failed:
            return self._backend
        try:
            from deep_translator import GoogleTranslator

            self._backend = GoogleTranslator(source="ar", target="en")
        except Exception:
            self._backend_failed = True
            self._backend = None
        return self._backend

    def translate(self, text: str) -> str:
        """Translate Arabic text to English. Returns original if not needed/failed."""
        if not text:
            return text
        text = text.strip()
        if not self.enabled or not has_arabic(text):
            return text
        if text in self._cache:
            return self._cache[text]

        backend = self._get_backend()
        if backend is None:
            return text
        try:
            result = backend.translate(text)
            if result and result.strip():
                result = result.strip()
                self._cache[text] = result
                return result
        except Exception:
            pass
        return text

    def translate_many(self, texts: list[str]) -> dict[str, str]:
        """Translate a list of strings, reusing the cache. Returns {original: english}."""
        out: dict[str, str] = {}
        for t in texts:
            out[t] = self.translate(t)
        return out
