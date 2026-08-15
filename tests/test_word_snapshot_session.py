from __future__ import annotations

from types import SimpleNamespace

import pytest

from office_mcp.errors import StaleSnapshotError
from office_mcp.word_backend import WordBackend, _DocumentEntry


def _backend_with_snapshot(current: dict[str, str]) -> WordBackend:
    backend = object.__new__(WordBackend)
    backend._snapshot_token = lambda entry: current["token"]  # type: ignore[method-assign]
    return backend


def test_snapshot_validation_requires_an_initial_acknowledgement() -> None:
    current = {"token": "snapshot-1"}
    backend = _backend_with_snapshot(current)
    entry = _DocumentEntry("doc-1", SimpleNamespace(), False)

    with pytest.raises(StaleSnapshotError, match="No acknowledged snapshot"):
        backend._validate_snapshot(entry, None)


def test_explicit_snapshot_initializes_and_session_snapshot_is_reused() -> None:
    current = {"token": "snapshot-1"}
    backend = _backend_with_snapshot(current)
    entry = _DocumentEntry("doc-1", SimpleNamespace(), False)

    assert backend._validate_snapshot(entry, "snapshot-1") == "snapshot-1"
    assert entry.acknowledged_snapshot == "snapshot-1"
    assert backend._validate_snapshot(entry, None) == "snapshot-1"


def test_external_change_rejects_session_snapshot_without_advancing_it() -> None:
    current = {"token": "snapshot-1"}
    backend = _backend_with_snapshot(current)
    entry = _DocumentEntry(
        "doc-1",
        SimpleNamespace(),
        False,
        acknowledged_snapshot="snapshot-1",
    )
    current["token"] = "snapshot-2"

    with pytest.raises(StaleSnapshotError, match="Document changed"):
        backend._validate_snapshot(entry, None)

    assert entry.acknowledged_snapshot == "snapshot-1"
    assert backend._validate_snapshot(entry, "snapshot-2") == "snapshot-2"
    assert entry.acknowledged_snapshot == "snapshot-2"


def test_acknowledged_snapshot_builds_document_ref_without_rehashing() -> None:
    backend = object.__new__(WordBackend)
    backend._document_path = lambda document: None  # type: ignore[method-assign]
    backend._is_active = lambda document: False  # type: ignore[method-assign]
    snapshot_calls = 0

    def snapshot(entry: _DocumentEntry) -> str:
        nonlocal snapshot_calls
        snapshot_calls += 1
        return "snapshot-1"

    backend._snapshot_token = snapshot  # type: ignore[method-assign]
    document = SimpleNamespace(Name="Example.docx", ReadOnly=False, Saved=False)
    entry = _DocumentEntry("doc-1", document, True)

    token = backend._acknowledge_snapshot(entry)
    ref = backend._document_ref(entry, snapshot_token=token)

    assert snapshot_calls == 1
    assert entry.acknowledged_snapshot == "snapshot-1"
    assert ref.snapshot_token == "snapshot-1"
    assert ref.document_id == "doc-1"
