"""Domain errors exposed by Office MCP."""

from __future__ import annotations


class OfficeMCPError(RuntimeError):
    """Base class for errors that are safe to show to an MCP client."""

    code = "office_mcp_error"
    retryable = False

    def __init__(self, message: str, *, detail: str | None = None) -> None:
        super().__init__(message)
        self.detail = detail

    def __str__(self) -> str:
        if self.detail:
            return f"[{self.code}] {super().__str__()} ({self.detail})"
        return f"[{self.code}] {super().__str__()}"


class ValidationError(OfficeMCPError):
    code = "validation_error"


class WordUnavailableError(OfficeMCPError):
    code = "word_unavailable"


class PowerPointUnavailableError(OfficeMCPError):
    code = "powerpoint_unavailable"


class FeatureUnavailableError(OfficeMCPError):
    code = "feature_unavailable"


class DocumentNotFoundError(OfficeMCPError):
    code = "document_not_found"


class DocumentReadOnlyError(OfficeMCPError):
    code = "document_read_only"


class PresentationNotFoundError(OfficeMCPError):
    code = "presentation_not_found"


class PresentationReadOnlyError(OfficeMCPError):
    code = "presentation_read_only"


class StaleSnapshotError(OfficeMCPError):
    code = "stale_snapshot"


class ConfirmationRequiredError(OfficeMCPError):
    code = "confirmation_required"


class WordBusyError(OfficeMCPError):
    code = "word_busy"
    retryable = True


class COMOperationError(OfficeMCPError):
    code = "com_operation_failed"


class PowerPointBusyError(OfficeMCPError):
    code = "powerpoint_busy"
    retryable = True


class PartialApplyError(OfficeMCPError):
    code = "partial_apply"
