"""Async service facade over the Word STA worker."""

from __future__ import annotations

from typing import Any, Callable

from .com_worker import ComWorker
from .word_backend import WordBackend


class WordService:
    def __init__(self, backend_factory: Callable[[], Any] = WordBackend) -> None:
        self._worker = ComWorker(backend_factory)

    async def call(self, method: str, /, **kwargs: Any) -> Any:
        return await self._worker.call(method, **kwargs)

    def call_sync(self, method: str, /, **kwargs: Any) -> Any:
        return self._worker.call_sync(method, **kwargs)

    def close(self) -> None:
        self._worker.close()
