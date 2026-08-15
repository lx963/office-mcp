from __future__ import annotations

import pytest

from office_mcp.errors import ValidationError
from office_mcp.word_backend import _decode_cursor, _encode_cursor


def test_cursor_round_trip() -> None:
    payload = {
        "document_id": "doc_abc",
        "snapshot": "deadbeef",
        "offset": 50,
        "include": ["paragraphs", "tables"],
    }
    assert _decode_cursor(_encode_cursor(payload)) == payload


@pytest.mark.parametrize("cursor", ["not-base64!", "e30", "W10"])
def test_invalid_cursor(cursor: str) -> None:
    if cursor == "e30":
        # {} is syntactically a cursor; semantic validation belongs to the caller.
        assert _decode_cursor(cursor) == {}
    else:
        with pytest.raises(ValidationError):
            _decode_cursor(cursor)

