"""Async service facade over the PowerPoint STA worker."""

from __future__ import annotations

from typing import Any, Callable

from .com_worker import ComWorker
from .errors import PowerPointUnavailableError
from .powerpoint_backend import PowerPointBackend


class PowerPointService:
    def __init__(self, backend_factory: Callable[[], Any] = PowerPointBackend) -> None:
        self._worker = ComWorker(
            backend_factory,
            product_name="PowerPoint",
            unavailable_error=PowerPointUnavailableError,
        )

    async def call(self, method: str, /, **kwargs: Any) -> Any:
        return await self._worker.call(method, **kwargs)

    def call_sync(self, method: str, /, **kwargs: Any) -> Any:
        return self._worker.call_sync(method, **kwargs)

    def close(self) -> None:
        self._worker.close()
