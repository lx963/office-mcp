"""Path and input policies for the local Office automation boundary."""

from __future__ import annotations

import re
from pathlib import Path
from urllib.parse import urlparse

from .errors import ValidationError

WORD_INPUT_EXTENSIONS = frozenset({".doc", ".docx", ".docm", ".dotx", ".dotm", ".rtf"})
WORD_SAVE_EXTENSIONS = frozenset({".doc", ".docx", ".docm", ".rtf"})
IMAGE_EXTENSIONS = frozenset({".bmp", ".emf", ".gif", ".jpeg", ".jpg", ".png", ".tif", ".tiff", ".wmf"})
PDF_EXTENSIONS = frozenset({".pdf"})
POWERPOINT_INPUT_EXTENSIONS = frozenset(
    {".ppt", ".pptx", ".pptm", ".pot", ".potx", ".potm", ".pps", ".ppsx", ".ppsm"}
)
POWERPOINT_TEMPLATE_EXTENSIONS = frozenset({".pptx", ".pptm", ".potx", ".potm"})
POWERPOINT_SAVE_EXTENSIONS = frozenset(
    {".ppt", ".pptx", ".pptm", ".pot", ".potx", ".potm", ".pps", ".ppsx", ".ppsm"}
)
POWERPOINT_THEME_EXTENSIONS = frozenset({".thmx"})
POWERPOINT_IMAGE_EXTENSIONS = IMAGE_EXTENSIONS | frozenset({".svg"})

_SAFE_FIELD_IDENTIFIER = re.compile(r"^[A-Za-z_][A-Za-z0-9_.:-]{0,127}$")


def resolve_local_path(
    raw_path: str,
    *,
    allowed_extensions: frozenset[str],
    must_exist: bool,
    label: str = "path",
) -> Path:
    """Validate an explicitly authorized local Windows path.

    Relative paths, URLs, and UNC paths are rejected deliberately. The caller's
    explicit absolute path is the authorization boundary for this local server.
    """

    if not raw_path or not raw_path.strip():
        raise ValidationError(f"{label} must not be empty")

    candidate_text = raw_path.strip().strip('"')
    parsed = urlparse(candidate_text)
    windows_drive_path = bool(re.match(r"^[A-Za-z]:[\\/]", candidate_text))
    if parsed.scheme and not windows_drive_path:
        raise ValidationError(f"{label} must be a local filesystem path, not a URL")
    if candidate_text.startswith(("\\\\", "//")):
        raise ValidationError(f"UNC paths are not supported for {label}")

    candidate = Path(candidate_text).expanduser()
    if not candidate.is_absolute():
        raise ValidationError(f"{label} must be an absolute path")

    resolved = candidate.resolve(strict=False)
    if resolved.suffix.lower() not in allowed_extensions:
        allowed = ", ".join(sorted(allowed_extensions))
        raise ValidationError(f"Unsupported {label} extension; expected one of: {allowed}")
    if must_exist and not resolved.is_file():
        raise ValidationError(f"{label} does not exist or is not a file: {resolved}")
    if not must_exist and not resolved.parent.is_dir():
        raise ValidationError(f"Parent directory does not exist: {resolved.parent}")
    return resolved


def resolve_local_directory(
    raw_path: str,
    *,
    must_exist: bool,
    label: str = "directory",
) -> Path:
    if not raw_path or not raw_path.strip():
        raise ValidationError(f"{label} must not be empty")

    candidate_text = raw_path.strip().strip('"')
    parsed = urlparse(candidate_text)
    windows_drive_path = bool(re.match(r"^[A-Za-z]:[\\/]", candidate_text))
    if parsed.scheme and not windows_drive_path:
        raise ValidationError(f"{label} must be a local filesystem path, not a URL")
    if candidate_text.startswith(("\\\\", "//")):
        raise ValidationError(f"UNC paths are not supported for {label}")

    candidate = Path(candidate_text).expanduser()
    if not candidate.is_absolute():
        raise ValidationError(f"{label} must be an absolute path")
    resolved = candidate.resolve(strict=False)
    if must_exist and not resolved.is_dir():
        raise ValidationError(f"{label} does not exist or is not a directory: {resolved}")
    if not must_exist and not resolved.parent.is_dir():
        raise ValidationError(f"Parent directory does not exist: {resolved.parent}")
    return resolved


def validate_field_identifier(value: str | None, *, field_type: str) -> str | None:
    if field_type not in {"ref", "seq"}:
        return value
    if not value or not _SAFE_FIELD_IDENTIFIER.fullmatch(value):
        raise ValidationError(
            f"{field_type} fields require a safe bookmark/sequence identifier"
        )
    return value


def is_web_or_mail_url(value: str) -> bool:
    parsed = urlparse(value)
    return parsed.scheme.lower() in {"http", "https", "mailto"} and bool(parsed.path or parsed.netloc)
