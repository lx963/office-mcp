"""A single-apartment worker that owns every Office COM proxy."""

from __future__ import annotations

import asyncio
import atexit
import logging
import queue
import threading
from concurrent.futures import Future
from dataclasses import dataclass
from typing import Any, Callable, Generic, TypeVar

from .errors import OfficeMCPError, WordUnavailableError

LOGGER = logging.getLogger(__name__)
T = TypeVar("T")


@dataclass(slots=True)
class _Request(Generic[T]):
    callable: Callable[[Any], T]
    future: Future[T]


class ComWorker:
    """Own a backend and all its COM references on one STA thread."""

    def __init__(
        self,
        backend_factory: Callable[[], Any],
        *,
        product_name: str = "Word",
        unavailable_error: type[OfficeMCPError] = WordUnavailableError,
    ) -> None:
        self._backend_factory = backend_factory
        self._product_name = product_name
        self._unavailable_error = unavailable_error
        self._queue: queue.Queue[_Request[Any] | None] = queue.Queue()
        self._thread: threading.Thread | None = None
        self._start_lock = threading.Lock()
        self._ready = threading.Event()
        self._startup_error: BaseException | None = None
        self._closed = False
        atexit.register(self.close)

    def _ensure_started(self) -> None:
        if self._thread and self._thread.is_alive():
            return
        with self._start_lock:
            if self._thread and self._thread.is_alive():
                return
            if self._closed:
                raise self._unavailable_error(
                    f"The {self._product_name} COM worker has already been closed"
                )
            self._thread = threading.Thread(
                target=self._run,
                name=f"office-mcp-{self._product_name.lower()}-sta",
                daemon=True,
            )
            self._thread.start()
            if not self._ready.wait(timeout=15):
                raise self._unavailable_error(
                    f"Timed out while starting the {self._product_name} COM worker"
                )
            if self._startup_error:
                raise self._unavailable_error(
                    "Unable to initialize Windows COM",
                    detail=str(self._startup_error),
                )

    def _run(self) -> None:
        pythoncom = None
        backend = None
        try:
            import pythoncom as _pythoncom

            pythoncom = _pythoncom
            pythoncom.CoInitializeEx(pythoncom.COINIT_APARTMENTTHREADED)
            backend = self._backend_factory()
        except BaseException as exc:  # pragma: no cover - platform dependent
            self._startup_error = exc
            self._ready.set()
            return

        self._ready.set()
        try:
            while True:
                request = self._queue.get()
                if request is None:
                    break
                if request.future.cancelled():
                    continue
                try:
                    result = request.callable(backend)
                except BaseException as exc:
                    request.future.set_exception(exc)
                else:
                    request.future.set_result(result)
                finally:
                    pythoncom.PumpWaitingMessages()
        finally:
            if backend is not None:
                try:
                    backend.shutdown()
                except Exception:
                    LOGGER.exception("%s backend shutdown failed", self._product_name)
            if pythoncom is not None:
                pythoncom.CoUninitialize()

    def submit(self, callable_: Callable[[Any], T]) -> Future[T]:
        self._ensure_started()
        future: Future[T] = Future()
        self._queue.put(_Request(callable_, future))
        return future

    async def call(self, method: str, /, **kwargs: Any) -> Any:
        future = self.submit(lambda backend: getattr(backend, method)(**kwargs))
        return await asyncio.wrap_future(future)

    def call_sync(self, method: str, /, **kwargs: Any) -> Any:
        return self.submit(lambda backend: getattr(backend, method)(**kwargs)).result()

    def close(self) -> None:
        if self._closed:
            return
        self._closed = True
        if self._thread and self._thread.is_alive():
            self._queue.put(None)
            self._thread.join(timeout=10)
