from __future__ import annotations

import asyncio
import threading

from office_mcp.word_service import WordService
from office_mcp.powerpoint_service import PowerPointService


class FakeBackend:
    def __init__(self) -> None:
        self.thread_id = threading.get_ident()
        self.closed = False

    def identify(self, *, value: int) -> tuple[int, int]:
        assert threading.get_ident() == self.thread_id
        return value, self.thread_id

    def shutdown(self) -> None:
        assert threading.get_ident() == self.thread_id
        self.closed = True


def test_word_service_serializes_calls_on_sta_worker() -> None:
    async def run() -> None:
        service = WordService(FakeBackend)
        try:
            results = await asyncio.gather(
                service.call("identify", value=1),
                service.call("identify", value=2),
                service.call("identify", value=3),
            )
            assert [item[0] for item in results] == [1, 2, 3]
            assert len({item[1] for item in results}) == 1
            assert results[0][1] != threading.get_ident()
        finally:
            service.close()

    asyncio.run(run())


def test_powerpoint_service_uses_the_same_sta_worker_contract() -> None:
    service = PowerPointService(FakeBackend)
    try:
        value, worker_thread = service.call_sync("identify", value=42)
        assert value == 42
        assert worker_thread != threading.get_ident()
    finally:
        service.close()
