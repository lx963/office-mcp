from __future__ import annotations

from pathlib import Path

import pytest

from office_mcp.errors import ValidationError
from office_mcp.security import (
    IMAGE_EXTENSIONS,
    WORD_INPUT_EXTENSIONS,
    is_web_or_mail_url,
    resolve_local_path,
    validate_field_identifier,
)


def test_resolve_existing_absolute_word_path(tmp_path: Path) -> None:
    document = tmp_path / "sample.docx"
    document.write_bytes(b"placeholder")

    resolved = resolve_local_path(
        str(document),
        allowed_extensions=WORD_INPUT_EXTENSIONS,
        must_exist=True,
    )

    assert resolved == document.resolve()


@pytest.mark.parametrize(
    "path",
    ["relative.docx", "https://example.com/report.docx", r"\\server\share\report.docx"],
)
def test_rejects_paths_outside_explicit_local_policy(path: str) -> None:
    with pytest.raises(ValidationError):
        resolve_local_path(path, allowed_extensions=WORD_INPUT_EXTENSIONS, must_exist=True)


def test_rejects_wrong_extension(tmp_path: Path) -> None:
    executable = tmp_path / "payload.exe"
    executable.write_bytes(b"not really an executable")
    with pytest.raises(ValidationError, match="Unsupported"):
        resolve_local_path(
            str(executable),
            allowed_extensions=IMAGE_EXTENSIONS,
            must_exist=True,
        )


@pytest.mark.parametrize("value", ["chapter_1", "Figure:Main", "item.2"])
def test_accepts_safe_field_identifiers(value: str) -> None:
    assert validate_field_identifier(value, field_type="ref") == value


@pytest.mark.parametrize("value", ["", "two words", 'x " DDEAUTO', "a\\b"])
def test_rejects_unsafe_field_identifiers(value: str) -> None:
    with pytest.raises(ValidationError):
        validate_field_identifier(value, field_type="seq")


@pytest.mark.parametrize(
    ("value", "expected"),
    [
        ("https://example.com", True),
        ("mailto:user@example.com", True),
        ("file:///C:/secret.docx", False),
        ("javascript:alert(1)", False),
    ],
)
def test_hyperlink_scheme_allowlist(value: str, expected: bool) -> None:
    assert is_web_or_mail_url(value) is expected

