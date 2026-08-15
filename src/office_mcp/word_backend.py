"""Microsoft Word and WPS Writer COM implementation.

This module is imported on every platform, but ``WordBackend`` is instantiated
only inside the Windows STA worker. No COM proxy may leave that thread.
"""

from __future__ import annotations

import base64
import hashlib
import json
import logging
import os
import platform
import re
import uuid
import winreg
from dataclasses import dataclass
from pathlib import Path
from typing import Any, Iterable

from .errors import (
    COMOperationError,
    ConfirmationRequiredError,
    DocumentNotFoundError,
    DocumentReadOnlyError,
    StaleSnapshotError,
    ValidationError,
    WordBusyError,
    WordUnavailableError,
)
from .models import (
    AddNoteEdit,
    ApplyEditsResult,
    BlockFormatting,
    ChangeSummary,
    CloseResult,
    DeleteRangeEdit,
    DocumentBlock,
    DocumentList,
    DocumentRef,
    DocumentSnapshot,
    ExportResult,
    FindMatch,
    FindResult,
    FindSelector,
    FormatParagraphEdit,
    FormatTableEdit,
    FormatTextEdit,
    InsertBreakEdit,
    InsertCaptionEdit,
    InsertFieldEdit,
    InsertHyperlinkEdit,
    InsertImageEdit,
    InsertTableEdit,
    InsertTextEdit,
    InsertTocEdit,
    PositionSelector,
    RangeLocator,
    RangeSelector,
    ReplaceTextEdit,
    SaveResult,
    SetHeaderFooterEdit,
    SetPageLayoutEdit,
    SetTableCellEdit,
    TableCell,
    TargetSelector,
    UndoResult,
    UpdateFieldsEdit,
    UpdateTocEdit,
    WordStatus,
)
from .security import (
    IMAGE_EXTENSIONS,
    PDF_EXTENSIONS,
    WORD_INPUT_EXTENSIONS,
    WORD_SAVE_EXTENSIONS,
    is_web_or_mail_url,
    resolve_local_path,
    validate_field_identifier,
)

LOGGER = logging.getLogger(__name__)

# Word-compatible enum values. Keeping these local avoids makepy-generated
# caches and works across 32-bit and 64-bit out-of-process COM servers.
WD_DO_NOT_SAVE_CHANGES = 0
WD_SAVE_CHANGES = -1
WD_ALERTS_NONE = 0
MSO_AUTOMATION_SECURITY_FORCE_DISABLE = 3
WD_FIND_STOP = 0
WD_COLLAPSE_END = 0
WD_COLLAPSE_START = 1
WD_WITHIN_TABLE = 12
WD_STATISTIC_WORDS = 0
WD_STATISTIC_PAGES = 2
WD_STATISTIC_CHARACTERS = 3
WD_AUTOFIT_FIXED = 0
WD_AUTOFIT_CONTENT = 1
WD_AUTOFIT_WINDOW = 2
WD_PAGE_BREAK = 7
WD_SECTION_BREAK_NEXT_PAGE = 2
WD_SECTION_BREAK_CONTINUOUS = 3
WD_SECTION_BREAK_EVEN_PAGE = 4
WD_SECTION_BREAK_ODD_PAGE = 5
WD_ORIENT_PORTRAIT = 0
WD_ORIENT_LANDSCAPE = 1
WD_HEADER_FOOTER_PRIMARY = 1
WD_HEADER_FOOTER_FIRST_PAGE = 2
WD_HEADER_FOOTER_EVEN_PAGES = 3
WD_FIELD_EMPTY = -1
WD_CAPTION_FIGURE = -1
WD_CAPTION_TABLE = -2
WD_CAPTION_EQUATION = -3
WD_CAPTION_POSITION_ABOVE = 0
WD_CAPTION_POSITION_BELOW = 1
WD_EXPORT_FORMAT_PDF = 17

WD_FORMAT_DOCUMENT = 0
WD_FORMAT_RTF = 6
WD_FORMAT_XML_DOCUMENT_MACRO_ENABLED = 13
WD_FORMAT_DOCUMENT_DEFAULT = 16

ALIGNMENT_TO_WORD = {"left": 0, "center": 1, "right": 2, "justify": 3}
WORD_TO_ALIGNMENT = {value: key for key, value in ALIGNMENT_TO_WORD.items()}
AUTOFIT_TO_WORD = {
    "fixed": WD_AUTOFIT_FIXED,
    "content": WD_AUTOFIT_CONTENT,
    "window": WD_AUTOFIT_WINDOW,
}
BREAK_TO_WORD = {
    "page": WD_PAGE_BREAK,
    "section_next": WD_SECTION_BREAK_NEXT_PAGE,
    "section_continuous": WD_SECTION_BREAK_CONTINUOUS,
    "section_even": WD_SECTION_BREAK_EVEN_PAGE,
    "section_odd": WD_SECTION_BREAK_ODD_PAGE,
}
HEADER_FOOTER_TO_WORD = {
    "primary": WD_HEADER_FOOTER_PRIMARY,
    "first_page": WD_HEADER_FOOTER_FIRST_PAGE,
    "even_pages": WD_HEADER_FOOTER_EVEN_PAGES,
}
CAPTION_TO_WORD = {
    "figure": WD_CAPTION_FIGURE,
    "table": WD_CAPTION_TABLE,
    "equation": WD_CAPTION_EQUATION,
}
SAVE_FORMATS = {
    ".doc": (WD_FORMAT_DOCUMENT, "doc"),
    ".docx": (WD_FORMAT_DOCUMENT_DEFAULT, "docx"),
    ".docm": (WD_FORMAT_XML_DOCUMENT_MACRO_ENABLED, "docm"),
    ".rtf": (WD_FORMAT_RTF, "rtf"),
}

STORY_CONSTANTS = {
    "main": 1,
    "footnotes": 2,
    "endnotes": 3,
    "header:even": 6,
    "header:primary": 7,
    "footer:even": 8,
    "footer:primary": 9,
    "header:first": 10,
    "footer:first": 11,
}

DEFAULT_BLOCKS = frozenset(
    {
        "paragraphs",
        "tables",
        "images",
        "sections",
        "headers_footers",
        "notes",
        "fields",
        "toc",
    }
)


@dataclass(frozen=True, slots=True)
class _WordProvider:
    name: str
    progid: str
    display_name: str
    product_name: str
    executable_name: str


@dataclass(frozen=True, slots=True)
class _ProviderRegistration:
    provider: _WordProvider
    registered: bool
    version: str | None = None
    product: str | None = None
    office_platform: str | None = None
    executable_path: str | None = None


WPS_PROVIDER = _WordProvider(
    name="wps",
    progid="KWPS.Application",
    display_name="WPS Writer",
    product_name="WPS Office",
    executable_name="wps.exe",
)
MICROSOFT_WORD_PROVIDER = _WordProvider(
    name="microsoft_word",
    progid="Word.Application",
    display_name="Microsoft Word",
    product_name="Microsoft Office",
    executable_name="winword.exe",
)

# Product choice is deliberate: WPS wins whenever its dedicated COM class is
# registered. Microsoft Word is used only when WPS is not registered.
WORD_PROVIDERS = (WPS_PROVIDER, MICROSOFT_WORD_PROVIDER)
WORD_PROVIDER_BY_NAME = {provider.name: provider for provider in WORD_PROVIDERS}


def _server_executable(command: str) -> str | None:
    match = re.match(r'\s*"?(.+?\.exe)"?(?:\s|$)', command, flags=re.IGNORECASE)
    return match.group(1) if match else None


def _choose_provider(
    registrations: Iterable[_ProviderRegistration],
    requested: str | None = None,
) -> _WordProvider | None:
    values = list(registrations)
    if requested is not None:
        provider = WORD_PROVIDER_BY_NAME.get(requested)
        if provider is None:
            raise ValueError(f"Unknown Word provider: {requested}")
        return provider
    for registration in values:
        if registration.registered:
            return registration.provider
    return None


@dataclass(slots=True)
class _DocumentEntry:
    document_id: str
    document: Any
    owned_by_server: bool
    server_revision: int = 0
    acknowledged_snapshot: str | None = None
    last_batch_id: str | None = None
    last_batch_snapshot: str | None = None


@dataclass(slots=True)
class _PreparedEdit:
    edit: Any
    ranges: list[Any]
    description: str
    affected_count: int = 1


def _clean_word_text(value: Any) -> str:
    if value is None:
        return ""
    return str(value).replace("\r\x07", "").rstrip("\r\x07")


def _sha256(value: str) -> str:
    return hashlib.sha256(value.encode("utf-8", errors="replace")).hexdigest()


def _safe_bool(value: Any) -> bool | None:
    if value in (-1, True):
        return True
    if value in (0, False):
        return False
    return None


def _safe_float(value: Any) -> float | None:
    try:
        number = float(value)
    except (TypeError, ValueError, OverflowError):
        return None
    if abs(number) > 1_000_000:
        return None
    return round(number, 2)


def _encode_cursor(payload: dict[str, Any]) -> str:
    raw = json.dumps(payload, separators=(",", ":"), sort_keys=True).encode("utf-8")
    return base64.urlsafe_b64encode(raw).decode("ascii").rstrip("=")


def _decode_cursor(cursor: str) -> dict[str, Any]:
    try:
        padding = "=" * (-len(cursor) % 4)
        value = json.loads(base64.urlsafe_b64decode(cursor + padding))
    except Exception as exc:
        raise ValidationError("Invalid pagination cursor") from exc
    if not isinstance(value, dict):
        raise ValidationError("Invalid pagination cursor")
    return value


class WordBackend:
    """Word object model adapter. Instantiate and call only on an STA thread."""

    def __init__(self, *, provider: str | None = None) -> None:
        if os.name != "nt":
            raise WordUnavailableError("Office MCP requires Windows")
        try:
            import pythoncom
            import pywintypes
            import win32api
            import win32com.client
        except ImportError as exc:  # pragma: no cover - dependency/install problem
            raise WordUnavailableError("pywin32 is not installed", detail=str(exc)) from exc
        if provider is not None and provider not in WORD_PROVIDER_BY_NAME:
            raise ValueError(f"Unknown Word provider: {provider}")
        self.pythoncom = pythoncom
        self.pywintypes = pywintypes
        self.win32api = win32api
        self.win32com = win32com.client
        self._provider_requested = provider
        self._provider: _WordProvider | None = None
        self._app: Any | None = None
        self._app_owned = False
        self._documents: dict[str, _DocumentEntry] = {}

    # -- application and document lifecycle ---------------------------------

    def _file_version(self, executable: str) -> str | None:
        try:
            info = self.win32api.GetFileVersionInfo(executable, "\\")
            parts = (
                int(info["FileVersionMS"]) >> 16,
                int(info["FileVersionMS"]) & 0xFFFF,
                int(info["FileVersionLS"]) >> 16,
                int(info["FileVersionLS"]) & 0xFFFF,
            )
            return ".".join(str(part) for part in parts)
        except Exception:
            for part in reversed(Path(executable).parts):
                if re.fullmatch(r"\d+(?:\.\d+){2,3}", part):
                    return part
        return None

    def _microsoft_office_metadata(self) -> tuple[str | None, str | None, str | None]:
        version = product = office_platform = None
        try:
            with winreg.OpenKey(
                winreg.HKEY_LOCAL_MACHINE,
                r"SOFTWARE\Microsoft\Office\ClickToRun\Configuration",
            ) as key:
                version = winreg.QueryValueEx(key, "VersionToReport")[0]
                product = winreg.QueryValueEx(key, "ProductReleaseIds")[0]
                office_platform = winreg.QueryValueEx(key, "Platform")[0]
        except OSError:
            pass
        return version, product, office_platform

    def _provider_registration(self, provider: _WordProvider) -> _ProviderRegistration:
        for office_platform, registry_view in (
            ("x64", winreg.KEY_WOW64_64KEY),
            ("x86", winreg.KEY_WOW64_32KEY),
        ):
            try:
                with winreg.OpenKey(
                    winreg.HKEY_CLASSES_ROOT,
                    rf"{provider.progid}\CLSID",
                    0,
                    winreg.KEY_READ | registry_view,
                ) as key:
                    clsid = str(winreg.QueryValueEx(key, None)[0])
                with winreg.OpenKey(
                    winreg.HKEY_CLASSES_ROOT,
                    rf"CLSID\{clsid}\LocalServer32",
                    0,
                    winreg.KEY_READ | registry_view,
                ) as key:
                    command = str(winreg.QueryValueEx(key, None)[0])
            except OSError:
                continue
            executable = _server_executable(command)
            if executable is None or Path(executable).name.lower() != provider.executable_name:
                # Some WPS installations register a compatibility Word CLSID in
                # the 32-bit view. It must not be reported as Microsoft Word.
                continue
            version = self._file_version(executable)
            product = provider.product_name
            detected_platform = office_platform
            if provider is MICROSOFT_WORD_PROVIDER:
                office_version, office_product, configured_platform = (
                    self._microsoft_office_metadata()
                )
                version = office_version or version
                product = office_product or product
                detected_platform = configured_platform or detected_platform
            return _ProviderRegistration(
                provider=provider,
                registered=True,
                version=version,
                product=product,
                office_platform=detected_platform,
                executable_path=executable,
            )
        return _ProviderRegistration(provider=provider, registered=False)

    def _provider_registrations(self) -> list[_ProviderRegistration]:
        return [self._provider_registration(provider) for provider in WORD_PROVIDERS]

    def _select_provider(
        self,
        registrations: Iterable[_ProviderRegistration] | None = None,
    ) -> _WordProvider | None:
        if self._provider is None:
            values = list(registrations) if registrations is not None else self._provider_registrations()
            self._provider = _choose_provider(values, self._provider_requested)
        return self._provider

    def _application_name(self) -> str:
        provider = self._provider or self._select_provider()
        return provider.display_name if provider is not None else "Word-compatible application"

    def _attach_running_app(self) -> Any | None:
        if self._app is not None:
            try:
                _ = self._app.Version
                return self._app
            except Exception:
                self._app = None
                self._app_owned = False
        provider = self._select_provider()
        if provider is None:
            return None
        try:
            # win32com's helper performs the required IUnknown -> IDispatch
            # query. Wrapping pythoncom.GetActiveObject directly fails on some
            # pywin32 versions because the returned PyIUnknown has no type info.
            self._app = self.win32com.GetActiveObject(provider.progid)
            self._app_owned = False
            return self._app
        except Exception:
            return None

    def _get_app(self, *, create: bool) -> Any:
        app = self._attach_running_app()
        provider = self._select_provider()
        if provider is None:
            raise WordUnavailableError(
                "Neither WPS Writer nor Microsoft Word is registered for COM automation"
            )
        if app is None and create:
            try:
                app = self.win32com.DispatchEx(provider.progid)
            except Exception as exc:
                raise WordUnavailableError(
                    f"{provider.display_name} could not be started",
                    detail=self._com_message(exc),
                ) from exc
            self._app = app
            self._app_owned = True
        if app is None:
            raise WordUnavailableError(f"{provider.display_name} is not currently running")
        if create:
            try:
                app.Visible = True
            except Exception as exc:
                raise self._translate_com_error(exc, "show the application") from exc
        return app

    def _com_message(self, exc: BaseException) -> str:
        if isinstance(exc, self.pywintypes.com_error):
            hresult = getattr(exc, "hresult", None)
            text = getattr(exc, "strerror", None) or str(exc)
            if hresult in (-2147418111, -2147417846):
                return f"{self._application_name()} is busy or displaying a modal dialog: {text}"
            return text
        return str(exc)

    def _translate_com_error(self, exc: BaseException, action: str) -> COMOperationError:
        message = self._com_message(exc)
        name = self._application_name()
        if "busy" in message.lower() or "modal" in message.lower():
            return WordBusyError(f"{name} could not {action}", detail=message)
        return COMOperationError(f"{name} could not {action}", detail=message)

    def _document_path(self, doc: Any) -> str | None:
        try:
            path = str(doc.Path)
            return str(Path(path) / str(doc.Name)) if path else None
        except Exception:
            return None

    def _document_key(self, doc: Any) -> str:
        path = self._document_path(doc)
        if path:
            return f"path:{os.path.normcase(os.path.abspath(path))}"
        try:
            return f"unsaved:{doc.Name}:{repr(doc._oleobj_)}"
        except Exception:
            return f"unsaved:{uuid.uuid4()}"

    def _register_document(self, doc: Any) -> _DocumentEntry:
        key = self._document_key(doc)
        for entry in self._documents.values():
            try:
                if self._document_key(entry.document) == key:
                    return entry
            except Exception:
                continue
        entry = _DocumentEntry(
            document_id=f"doc_{uuid.uuid4().hex}",
            document=doc,
            owned_by_server=self._app_owned,
        )
        self._documents[entry.document_id] = entry
        return entry

    def _active_entry(self) -> _DocumentEntry:
        app = self._get_app(create=False)
        try:
            doc = app.ActiveDocument
        except Exception as exc:
            raise DocumentNotFoundError(
                f"{self._application_name()} has no active document"
            ) from exc
        return self._register_document(doc)

    def _entry(self, document_id: str) -> _DocumentEntry:
        if document_id == "active":
            return self._active_entry()
        entry = self._documents.get(document_id)
        if entry is None:
            # Refresh the registry before declaring a caller's ID stale.
            self._register_open_documents()
            entry = self._documents.get(document_id)
        if entry is None:
            raise DocumentNotFoundError(f"Unknown document_id: {document_id}")
        try:
            _ = entry.document.Name
        except Exception as exc:
            self._documents.pop(document_id, None)
            raise DocumentNotFoundError(f"Document is no longer open: {document_id}") from exc
        return entry

    def _register_open_documents(self) -> None:
        app = self._attach_running_app()
        if app is None:
            return
        stale = set(self._documents)
        try:
            for index in range(1, int(app.Documents.Count) + 1):
                entry = self._register_document(app.Documents(index))
                stale.discard(entry.document_id)
        except Exception:
            return
        for document_id in stale:
            try:
                _ = self._documents[document_id].document.Name
            except Exception:
                self._documents.pop(document_id, None)

    def _is_active(self, doc: Any) -> bool:
        try:
            return self._document_key(self._get_app(create=False).ActiveDocument) == self._document_key(doc)
        except Exception:
            return False

    def _snapshot_token(self, entry: _DocumentEntry) -> str:
        doc = entry.document
        try:
            text = str(doc.Content.Text)
            structure = (
                int(doc.Paragraphs.Count),
                int(doc.Tables.Count),
                int(doc.Sections.Count),
                int(doc.Fields.Count),
                int(doc.InlineShapes.Count),
                bool(doc.Saved),
                entry.server_revision,
            )
        except Exception as exc:
            raise self._translate_com_error(exc, "read the document state") from exc
        digest = hashlib.sha256()
        digest.update(text.encode("utf-8", errors="replace"))
        digest.update(repr(structure).encode("ascii"))
        return digest.hexdigest()

    def _document_ref(
        self,
        entry: _DocumentEntry,
        *,
        snapshot_token: str | None = None,
    ) -> DocumentRef:
        doc = entry.document
        token = (
            snapshot_token
            if snapshot_token is not None
            else self._snapshot_token(entry)
        )
        return DocumentRef(
            document_id=entry.document_id,
            name=str(doc.Name),
            path=self._document_path(doc),
            active=self._is_active(doc),
            read_only=bool(doc.ReadOnly),
            saved=bool(doc.Saved),
            owned_by_server=entry.owned_by_server,
            snapshot_token=token,
        )

    def _acknowledge_snapshot(
        self,
        entry: _DocumentEntry,
        snapshot_token: str | None = None,
    ) -> str:
        token = (
            snapshot_token
            if snapshot_token is not None
            else self._snapshot_token(entry)
        )
        entry.acknowledged_snapshot = token
        return token

    def _validate_snapshot(
        self,
        entry: _DocumentEntry,
        snapshot_token: str | None,
    ) -> str:
        current_snapshot = self._snapshot_token(entry)
        expected_snapshot = (
            snapshot_token
            if snapshot_token is not None
            else entry.acknowledged_snapshot
        )
        if expected_snapshot is None:
            raise StaleSnapshotError(
                "No acknowledged snapshot is available for this document; "
                "read it first or supply snapshot_token"
            )
        if expected_snapshot != current_snapshot:
            raise StaleSnapshotError(
                "Document changed after the acknowledged snapshot; "
                "read it again or supply the latest snapshot_token"
            )
        entry.acknowledged_snapshot = current_snapshot
        return current_snapshot

    def status(self) -> WordStatus:
        registrations = self._provider_registrations()
        provider = self._select_provider(registrations)
        available = [
            registration.provider.name
            for registration in registrations
            if registration.registered
        ]
        selected_registration = next(
            (
                registration
                for registration in registrations
                if provider is not None and registration.provider.name == provider.name
            ),
            None,
        )
        version = selected_registration.version if selected_registration else None
        product = selected_registration.product if selected_registration else None
        office_platform = (
            selected_registration.office_platform if selected_registration else None
        )
        app = self._attach_running_app()
        active_id = active_name = None
        if app is not None:
            try:
                entry = self._register_document(app.ActiveDocument)
                active_id = entry.document_id
                active_name = str(entry.document.Name)
                version = str(app.Version)
            except Exception:
                pass
        return WordStatus(
            supported_platform=platform.system() == "Windows",
            word_registered=bool(available),
            word_running=app is not None,
            word_provider=provider.name if provider is not None else None,
            available_word_providers=available,
            word_version=version,
            office_product=product,
            office_platform=office_platform,
            active_document_id=active_id,
            active_document_name=active_name,
            message=(
                f"{provider.display_name} is ready"
                if app is not None and provider is not None
                else (
                    f"{provider.display_name} is registered for COM automation"
                    if provider is not None
                    else "Neither WPS Writer nor Microsoft Word is registered for COM automation"
                )
            ),
        )

    def list_documents(self) -> DocumentList:
        self._register_open_documents()
        documents: list[DocumentRef] = []
        for entry in list(self._documents.values()):
            try:
                documents.append(self._document_ref(entry))
            except DocumentNotFoundError:
                self._documents.pop(entry.document_id, None)
        documents.sort(key=lambda item: (not item.active, item.name.lower()))
        return DocumentList(documents=documents)

    def open_document(self, *, path: str, read_only: bool = False) -> DocumentRef:
        resolved = resolve_local_path(
            path,
            allowed_extensions=WORD_INPUT_EXTENSIONS,
            must_exist=True,
            label="document path",
        )
        app = self._get_app(create=True)
        normalized = os.path.normcase(str(resolved))
        for index in range(1, int(app.Documents.Count) + 1):
            doc = app.Documents(index)
            existing = self._document_path(doc)
            if existing and os.path.normcase(str(Path(existing).resolve(strict=False))) == normalized:
                doc.Activate()
                entry = self._register_document(doc)
                token = self._acknowledge_snapshot(entry)
                return self._document_ref(entry, snapshot_token=token)

        old_security = None
        try:
            old_security = app.AutomationSecurity
            app.AutomationSecurity = MSO_AUTOMATION_SECURITY_FORCE_DISABLE
            doc = app.Documents.Open(
                FileName=str(resolved),
                ConfirmConversions=False,
                ReadOnly=bool(read_only),
                AddToRecentFiles=False,
                Visible=True,
                OpenAndRepair=False,
            )
            doc.Activate()
        except Exception as exc:
            raise self._translate_com_error(exc, f"open {resolved.name}") from exc
        finally:
            if old_security is not None:
                try:
                    app.AutomationSecurity = old_security
                except Exception:
                    pass
        entry = self._register_document(doc)
        token = self._acknowledge_snapshot(entry)
        return self._document_ref(entry, snapshot_token=token)

    def create_document(self, *, template_path: str | None = None) -> DocumentRef:
        app = self._get_app(create=True)
        template = ""
        if template_path:
            template = str(
                resolve_local_path(
                    template_path,
                    allowed_extensions=frozenset({".dotx", ".dotm", ".docx", ".docm"}),
                    must_exist=True,
                    label="template path",
                )
            )
        old_security = None
        try:
            old_security = app.AutomationSecurity
            app.AutomationSecurity = MSO_AUTOMATION_SECURITY_FORCE_DISABLE
            doc = app.Documents.Add(Template=template, NewTemplate=False, Visible=True)
            doc.Activate()
        except Exception as exc:
            raise self._translate_com_error(exc, "create a document") from exc
        finally:
            if old_security is not None:
                try:
                    app.AutomationSecurity = old_security
                except Exception:
                    pass
        entry = self._register_document(doc)
        token = self._acknowledge_snapshot(entry)
        return self._document_ref(entry, snapshot_token=token)

    # -- locators, reads, and search -----------------------------------------

    def _story_range(self, doc: Any, story: str) -> Any:
        if story == "main":
            return doc.Content.Duplicate
        story_type = STORY_CONSTANTS.get(story)
        if story_type is None:
            raise ValidationError(f"Unsupported Word story: {story}")
        try:
            return doc.StoryRanges(story_type).Duplicate
        except Exception as exc:
            raise ValidationError(f"The document has no {story} story") from exc

    def _make_locator(self, entry: _DocumentEntry, rng: Any, *, story: str = "main") -> RangeLocator:
        raw_text = str(rng.Text or "")
        return RangeLocator(
            document_id=entry.document_id,
            story=story,
            start=int(rng.Start),
            end=int(rng.End),
            text_sha256=_sha256(raw_text),
            text_preview=_clean_word_text(raw_text)[:160],
        )

    def _range_from_locator(self, entry: _DocumentEntry, locator: RangeLocator) -> Any:
        if locator.document_id != entry.document_id:
            raise ValidationError("Range locator belongs to a different document")
        story = self._story_range(entry.document, locator.story)
        if locator.start < int(story.Start) or locator.end > int(story.End):
            raise StaleSnapshotError("Range locator is outside the current document story")
        rng = story.Duplicate
        rng.SetRange(Start=locator.start, End=locator.end)
        if _sha256(str(rng.Text or "")) != locator.text_sha256:
            raise StaleSnapshotError(
                "The target text changed after it was read; read or search the document again"
            )
        return rng

    def _find_ranges(
        self,
        doc: Any,
        *,
        query: str,
        match_case: bool,
        whole_word: bool,
        wildcards: bool,
        start: int = 0,
        limit: int = 101,
    ) -> list[Any]:
        if not query:
            raise ValidationError("Search query must not be empty")
        content_end = int(doc.Content.End)
        position = max(int(doc.Content.Start), start)
        found: list[Any] = []
        while position < content_end and len(found) < limit:
            search_range = doc.Range(Start=position, End=content_end)
            finder = search_range.Find
            finder.ClearFormatting()
            finder.Replacement.ClearFormatting()
            success = finder.Execute(
                FindText=query,
                MatchCase=bool(match_case),
                MatchWholeWord=bool(whole_word),
                MatchWildcards=bool(wildcards),
                Forward=True,
                Wrap=WD_FIND_STOP,
                Format=False,
            )
            if not success:
                break
            result = search_range.Duplicate
            found.append(result)
            next_position = int(result.End)
            if next_position <= position:
                next_position = position + 1
            position = next_position
        return found

    def _resolve_selector(self, entry: _DocumentEntry, selector: TargetSelector) -> Any:
        doc = entry.document
        if isinstance(selector, PositionSelector):
            if selector.type == "document_start":
                return doc.Range(Start=int(doc.Content.Start), End=int(doc.Content.Start))
            if selector.type == "document_end":
                end = max(int(doc.Content.Start), int(doc.Content.End) - 1)
                return doc.Range(Start=end, End=end)
            selection = self._get_app(create=False).Selection
            try:
                if self._document_key(selection.Document) != self._document_key(doc):
                    raise ValidationError(
                        f"The {self._application_name()} selection belongs to a different document"
                    )
            except AttributeError as exc:
                raise ValidationError(
                    f"{self._application_name()} has no text selection"
                ) from exc
            return selection.Range.Duplicate
        if isinstance(selector, RangeSelector):
            return self._range_from_locator(entry, selector.locator)
        if isinstance(selector, FindSelector):
            matches = self._find_ranges(
                doc,
                query=selector.query,
                match_case=selector.match_case,
                whole_word=selector.whole_word,
                wildcards=selector.wildcards,
                limit=selector.occurrence,
            )
            if len(matches) < selector.occurrence:
                raise ValidationError(
                    f"Search occurrence {selector.occurrence} was not found: {selector.query!r}"
                )
            return matches[selector.occurrence - 1]
        raise ValidationError(f"Unsupported target selector: {type(selector).__name__}")

    def _style_name(self, rng: Any) -> str | None:
        try:
            style = rng.Style
            return str(style.NameLocal)
        except Exception:
            try:
                return str(rng.Style)
            except Exception:
                return None

    def _range_formatting(self, rng: Any) -> BlockFormatting:
        try:
            font = rng.Font
            paragraph = rng.ParagraphFormat
            return BlockFormatting(
                style=self._style_name(rng),
                alignment=WORD_TO_ALIGNMENT.get(int(paragraph.Alignment)),
                font_name=str(font.Name) if font.Name else None,
                font_size=_safe_float(font.Size),
                bold=_safe_bool(font.Bold),
                italic=_safe_bool(font.Italic),
            )
        except Exception:
            return BlockFormatting(style=self._style_name(rng))

    def _table_block(self, entry: _DocumentEntry, table: Any, index: int) -> DocumentBlock:
        cells: list[TableCell] = []
        try:
            for cell_index in range(1, int(table.Range.Cells.Count) + 1):
                cell = table.Range.Cells(cell_index)
                cells.append(
                    TableCell(
                        row=int(cell.RowIndex),
                        column=int(cell.ColumnIndex),
                        text=_clean_word_text(cell.Range.Text),
                    )
                )
        except Exception:
            # Vertically merged Word tables can reject RowIndex/ColumnIndex for a
            # subset of cells. Return the cells collected so far plus metadata.
            pass
        return DocumentBlock(
            kind="table",
            locator=self._make_locator(entry, table.Range),
            cells=cells,
            metadata={
                "table_index": index,
                "rows": int(table.Rows.Count),
                "columns": int(table.Columns.Count),
                "style": self._style_name(table.Range),
            },
        )

    def _header_footer_blocks(self, entry: _DocumentEntry) -> list[DocumentBlock]:
        blocks: list[DocumentBlock] = []
        doc = entry.document
        variants = {
            WD_HEADER_FOOTER_PRIMARY: "primary",
            WD_HEADER_FOOTER_FIRST_PAGE: "first",
            WD_HEADER_FOOTER_EVEN_PAGES: "even",
        }
        for section_index in range(1, int(doc.Sections.Count) + 1):
            section = doc.Sections(section_index)
            for kind, collection in (("header", section.Headers), ("footer", section.Footers)):
                for variant_index, variant_name in variants.items():
                    try:
                        item = collection(variant_index)
                        if not bool(item.Exists):
                            continue
                        rng = item.Range
                        story = f"{kind}:{variant_name}"
                        blocks.append(
                            DocumentBlock(
                                kind=kind,
                                locator=self._make_locator(entry, rng, story=story),
                                text=_clean_word_text(rng.Text),
                                metadata={
                                    "section_index": section_index,
                                    "variant": variant_name,
                                    "link_to_previous": bool(item.LinkToPrevious),
                                },
                            )
                        )
                    except Exception:
                        continue
        return blocks

    def _property_value(self, doc: Any, name: str) -> str | None:
        try:
            value = doc.BuiltInDocumentProperties(name).Value
            return str(value) if value is not None else None
        except Exception:
            return None

    def _collect_blocks(self, entry: _DocumentEntry, include: set[str]) -> list[DocumentBlock]:
        doc = entry.document
        main_blocks: list[tuple[int, int, DocumentBlock]] = []
        auxiliary: list[DocumentBlock] = []

        if "paragraphs" in include:
            for index in range(1, int(doc.Paragraphs.Count) + 1):
                paragraph = doc.Paragraphs(index)
                rng = paragraph.Range
                try:
                    if bool(rng.Information(WD_WITHIN_TABLE)):
                        continue
                except Exception:
                    pass
                block = DocumentBlock(
                    kind="paragraph",
                    locator=self._make_locator(entry, rng),
                    text=_clean_word_text(rng.Text),
                    formatting=self._range_formatting(rng),
                    metadata={"paragraph_index": index},
                )
                main_blocks.append((int(rng.Start), 0, block))

        if "tables" in include:
            for index in range(1, int(doc.Tables.Count) + 1):
                table = doc.Tables(index)
                main_blocks.append((int(table.Range.Start), 1, self._table_block(entry, table, index)))

        if "images" in include:
            for index in range(1, int(doc.InlineShapes.Count) + 1):
                shape = doc.InlineShapes(index)
                rng = shape.Range
                block = DocumentBlock(
                    kind="image",
                    locator=self._make_locator(entry, rng),
                    metadata={
                        "image_index": index,
                        "width_points": round(float(shape.Width), 2),
                        "height_points": round(float(shape.Height), 2),
                        "alt_text": str(shape.AlternativeText or ""),
                    },
                )
                main_blocks.append((int(rng.Start), 2, block))

        if "sections" in include:
            for index in range(1, int(doc.Sections.Count) + 1):
                section = doc.Sections(index)
                setup = section.PageSetup
                block = DocumentBlock(
                    kind="section",
                    locator=self._make_locator(entry, section.Range),
                    metadata={
                        "section_index": index,
                        "orientation": "landscape" if int(setup.Orientation) == 1 else "portrait",
                        "top_margin": round(float(setup.TopMargin), 2),
                        "bottom_margin": round(float(setup.BottomMargin), 2),
                        "left_margin": round(float(setup.LeftMargin), 2),
                        "right_margin": round(float(setup.RightMargin), 2),
                    },
                )
                main_blocks.append((int(section.Range.Start), 3, block))

        if "fields" in include:
            for index in range(1, int(doc.Fields.Count) + 1):
                field = doc.Fields(index)
                result_range = field.Result
                block = DocumentBlock(
                    kind="field",
                    locator=self._make_locator(entry, result_range),
                    text=_clean_word_text(result_range.Text),
                    metadata={
                        "field_index": index,
                        "code": _clean_word_text(field.Code.Text),
                        "field_type": int(field.Type),
                    },
                )
                main_blocks.append((int(result_range.Start), 4, block))

        if "toc" in include:
            for index in range(1, int(doc.TablesOfContents.Count) + 1):
                toc = doc.TablesOfContents(index)
                rng = toc.Range
                main_blocks.append(
                    (
                        int(rng.Start),
                        5,
                        DocumentBlock(
                            kind="toc",
                            locator=self._make_locator(entry, rng),
                            text=_clean_word_text(rng.Text),
                            metadata={"toc_index": index},
                        ),
                    )
                )

        if "notes" in include:
            for kind, collection, story in (
                ("footnote", doc.Footnotes, "footnotes"),
                ("endnote", doc.Endnotes, "endnotes"),
            ):
                for index in range(1, int(collection.Count) + 1):
                    note = collection(index)
                    auxiliary.append(
                        DocumentBlock(
                            kind=kind,
                            locator=self._make_locator(entry, note.Range, story=story),
                            text=_clean_word_text(note.Range.Text),
                            metadata={
                                "note_index": index,
                                "reference_start": int(note.Reference.Start),
                            },
                        )
                    )

        if "headers_footers" in include:
            auxiliary.extend(self._header_footer_blocks(entry))

        main_blocks.sort(key=lambda item: (item[0], item[1]))
        return [item[2] for item in main_blocks] + auxiliary

    def read_document(
        self,
        *,
        document_id: str,
        cursor: str | None = None,
        limit: int = 50,
        include: list[str] | None = None,
    ) -> DocumentSnapshot:
        if not 1 <= limit <= 200:
            raise ValidationError("limit must be between 1 and 200")
        entry = self._entry(document_id)
        doc = entry.document
        requested = set(DEFAULT_BLOCKS if include is None else include)
        unknown = requested - DEFAULT_BLOCKS
        if unknown:
            raise ValidationError(f"Unknown block categories: {', '.join(sorted(unknown))}")
        token = self._snapshot_token(entry)
        offset = 0
        if cursor:
            payload = _decode_cursor(cursor)
            if payload.get("document_id") != entry.document_id or payload.get("snapshot") != token:
                raise StaleSnapshotError("The document changed after this cursor was issued")
            if set(payload.get("include", [])) != requested:
                raise ValidationError("Cursor was issued for a different include set")
            offset = int(payload.get("offset", 0))

        blocks = self._collect_blocks(entry, requested)
        page = blocks[offset : offset + limit]
        next_cursor = None
        if offset + limit < len(blocks):
            next_cursor = _encode_cursor(
                {
                    "document_id": entry.document_id,
                    "snapshot": token,
                    "offset": offset + limit,
                    "include": sorted(requested),
                }
            )
        self._acknowledge_snapshot(entry, token)
        ref = self._document_ref(entry, snapshot_token=token)
        try:
            page_count = int(doc.ComputeStatistics(WD_STATISTIC_PAGES))
            word_count = int(doc.ComputeStatistics(WD_STATISTIC_WORDS))
            character_count = int(doc.ComputeStatistics(WD_STATISTIC_CHARACTERS))
        except Exception:
            page_count = word_count = character_count = None
        return DocumentSnapshot(
            document=ref,
            title=self._property_value(doc, "Title"),
            author=self._property_value(doc, "Author"),
            page_count=page_count,
            word_count=word_count,
            character_count=character_count,
            blocks=page,
            next_cursor=next_cursor,
        )

    def find(
        self,
        *,
        document_id: str,
        query: str,
        match_case: bool = False,
        whole_word: bool = False,
        wildcards: bool = False,
        cursor: str | None = None,
        limit: int = 50,
    ) -> FindResult:
        if not 1 <= limit <= 100:
            raise ValidationError("limit must be between 1 and 100")
        entry = self._entry(document_id)
        token = self._snapshot_token(entry)
        start = int(entry.document.Content.Start)
        ordinal = 1
        if cursor:
            payload = _decode_cursor(cursor)
            expected = {
                "document_id": entry.document_id,
                "snapshot": token,
                "query": query,
                "match_case": match_case,
                "whole_word": whole_word,
                "wildcards": wildcards,
            }
            if any(payload.get(key) != value for key, value in expected.items()):
                raise StaleSnapshotError("Search cursor is stale or belongs to another query")
            start = int(payload.get("start", start))
            ordinal = int(payload.get("ordinal", ordinal))

        ranges = self._find_ranges(
            entry.document,
            query=query,
            match_case=match_case,
            whole_word=whole_word,
            wildcards=wildcards,
            start=start,
            limit=limit + 1,
        )
        visible = ranges[:limit]
        matches = [
            FindMatch(locator=self._make_locator(entry, rng), ordinal=ordinal + index)
            for index, rng in enumerate(visible)
        ]
        next_cursor = None
        if len(ranges) > limit and visible:
            next_cursor = _encode_cursor(
                {
                    "document_id": entry.document_id,
                    "snapshot": token,
                    "query": query,
                    "match_case": match_case,
                    "whole_word": whole_word,
                    "wildcards": wildcards,
                    "start": int(visible[-1].End),
                    "ordinal": ordinal + len(visible),
                }
            )
        self._acknowledge_snapshot(entry, token)
        return FindResult(
            document=self._document_ref(entry, snapshot_token=token),
            matches=matches,
            next_cursor=next_cursor,
        )

    # -- editing --------------------------------------------------------------

    def _require_writeable(self, entry: _DocumentEntry) -> None:
        if bool(entry.document.ReadOnly):
            raise DocumentReadOnlyError(f"Document is read-only: {entry.document.Name}")
        try:
            if int(entry.document.ProtectionType) != -1:
                raise DocumentReadOnlyError("Document protection prevents editing")
        except DocumentReadOnlyError:
            raise
        except Exception:
            pass

    def _prepare_edit(self, entry: _DocumentEntry, edit: Any) -> _PreparedEdit:
        ranges: list[Any] = []
        description = edit.type.replace("_", " ")
        count = 1
        target = getattr(edit, "target", None)
        if target is not None:
            ranges.append(self._resolve_selector(entry, target).Duplicate)

        if isinstance(edit, ReplaceTextEdit):
            ranges = self._find_ranges(
                entry.document,
                query=edit.query,
                match_case=edit.match_case,
                whole_word=edit.whole_word,
                wildcards=edit.wildcards,
                limit=edit.max_replacements,
            )
            count = len(ranges)
            description = f"replace {count} occurrence(s) of {edit.query!r}"
        elif isinstance(edit, InsertImageEdit):
            edit.path = str(
                resolve_local_path(
                    edit.path,
                    allowed_extensions=IMAGE_EXTENSIONS,
                    must_exist=True,
                    label="image path",
                )
            )
        elif isinstance(edit, InsertHyperlinkEdit):
            if not is_web_or_mail_url(edit.address):
                raise ValidationError("Hyperlink address must use http, https, or mailto")
        elif isinstance(edit, InsertFieldEdit):
            validate_field_identifier(edit.argument, field_type=edit.field_type)
        elif isinstance(edit, (SetTableCellEdit, FormatTableEdit)):
            if edit.table_index > int(entry.document.Tables.Count):
                raise ValidationError(f"table_index {edit.table_index} does not exist")
            if isinstance(edit, SetTableCellEdit):
                table = entry.document.Tables(edit.table_index)
                try:
                    table.Cell(edit.row, edit.column)
                except Exception as exc:
                    raise ValidationError(
                        f"Table {edit.table_index} has no cell ({edit.row}, {edit.column})"
                    ) from exc
        elif isinstance(edit, (SetHeaderFooterEdit, SetPageLayoutEdit)):
            if edit.section_index > int(entry.document.Sections.Count):
                raise ValidationError(f"section_index {edit.section_index} does not exist")
        elif isinstance(edit, UpdateTocEdit):
            if edit.toc_index and edit.toc_index > int(entry.document.TablesOfContents.Count):
                raise ValidationError(f"toc_index {edit.toc_index} does not exist")
        return _PreparedEdit(edit=edit, ranges=ranges, description=description, affected_count=count)

    def _set_text_format(self, rng: Any, value: Any) -> None:
        font = rng.Font
        if value.font_name is not None:
            font.Name = value.font_name
        if value.font_size is not None:
            font.Size = float(value.font_size)
        if value.bold is not None:
            font.Bold = -1 if value.bold else 0
        if value.italic is not None:
            font.Italic = -1 if value.italic else 0
        if value.underline is not None:
            font.Underline = 1 if value.underline else 0
        if value.strike_through is not None:
            font.StrikeThrough = -1 if value.strike_through else 0
        if value.color_hex is not None:
            rgb = value.color_hex.removeprefix("#")
            red, green, blue = int(rgb[0:2], 16), int(rgb[2:4], 16), int(rgb[4:6], 16)
            font.Color = red + (green << 8) + (blue << 16)

    def _set_paragraph_format(self, rng: Any, value: Any) -> None:
        if value.style is not None:
            rng.Style = value.style
        paragraph = rng.ParagraphFormat
        if value.alignment is not None:
            paragraph.Alignment = ALIGNMENT_TO_WORD[value.alignment]
        if value.line_spacing is not None:
            paragraph.LineSpacingRule = 5  # wdLineSpaceMultiple
            paragraph.LineSpacing = float(value.line_spacing) * 12.0
        if value.space_before is not None:
            paragraph.SpaceBefore = float(value.space_before)
        if value.space_after is not None:
            paragraph.SpaceAfter = float(value.space_after)
        if value.left_indent is not None:
            paragraph.LeftIndent = float(value.left_indent)
        if value.right_indent is not None:
            paragraph.RightIndent = float(value.right_indent)
        if value.first_line_indent is not None:
            paragraph.FirstLineIndent = float(value.first_line_indent)
        if value.keep_with_next is not None:
            paragraph.KeepWithNext = -1 if value.keep_with_next else 0
        if value.page_break_before is not None:
            paragraph.PageBreakBefore = -1 if value.page_break_before else 0
        if value.list_mode == "none":
            rng.ListFormat.RemoveNumbers()
        elif value.list_mode == "bullet":
            rng.ListFormat.ApplyBulletDefault()
        elif value.list_mode == "number":
            rng.ListFormat.ApplyNumberDefault()

    def _field_code(self, edit: InsertFieldEdit) -> str:
        field_type = edit.field_type
        if field_type == "date":
            return "DATE \\@ \"yyyy-MM-dd\""
        if field_type == "time":
            return "TIME \\@ \"HH:mm\""
        if field_type == "page":
            return "PAGE"
        if field_type == "numpages":
            return "NUMPAGES"
        if field_type == "filename":
            return "FILENAME"
        if field_type == "author":
            return "AUTHOR"
        if field_type == "title":
            return "TITLE"
        if field_type == "ref":
            return f"REF {edit.argument} \\h"
        if field_type == "seq":
            return f"SEQ {edit.argument} \\* ARABIC"
        raise ValidationError(f"Unsupported field type: {field_type}")

    def _update_all_fields(self, doc: Any) -> None:
        for story_type in STORY_CONSTANTS.values():
            try:
                story = doc.StoryRanges(story_type)
            except Exception:
                continue
            while story is not None:
                try:
                    story.Fields.Update()
                    story = story.NextStoryRange
                except Exception:
                    break

    def _apply_prepared(self, entry: _DocumentEntry, prepared: _PreparedEdit) -> None:
        edit = prepared.edit
        doc = entry.document
        rng = prepared.ranges[0] if prepared.ranges else None

        if isinstance(edit, InsertTextEdit):
            if edit.mode == "before":
                rng.Collapse(WD_COLLAPSE_START)
            elif edit.mode == "after":
                rng.Collapse(WD_COLLAPSE_END)
            rng.Text = edit.text
        elif isinstance(edit, ReplaceTextEdit):
            for matched in reversed(prepared.ranges):
                matched.Text = edit.replacement
        elif isinstance(edit, DeleteRangeEdit):
            rng.Delete()
        elif isinstance(edit, FormatTextEdit):
            self._set_text_format(rng, edit.format)
        elif isinstance(edit, FormatParagraphEdit):
            self._set_paragraph_format(rng, edit.format)
        elif isinstance(edit, InsertTableEdit):
            rng.Collapse(WD_COLLAPSE_START)
            table = doc.Tables.Add(Range=rng, NumRows=edit.rows, NumColumns=edit.columns)
            if edit.data:
                for row_index, row in enumerate(edit.data[: edit.rows], start=1):
                    for column_index, value in enumerate(row[: edit.columns], start=1):
                        table.Cell(row_index, column_index).Range.Text = value
            if edit.style:
                table.Style = edit.style
            table.AutoFitBehavior(AUTOFIT_TO_WORD[edit.autofit])
            if edit.header_row:
                table.Rows(1).HeadingFormat = -1
        elif isinstance(edit, SetTableCellEdit):
            doc.Tables(edit.table_index).Cell(edit.row, edit.column).Range.Text = edit.text
        elif isinstance(edit, FormatTableEdit):
            table = doc.Tables(edit.table_index)
            if edit.style is not None:
                table.Style = edit.style
            if edit.autofit is not None:
                table.AutoFitBehavior(AUTOFIT_TO_WORD[edit.autofit])
            if edit.header_row is not None:
                table.Rows(1).HeadingFormat = -1 if edit.header_row else 0
        elif isinstance(edit, InsertImageEdit):
            rng.Collapse(WD_COLLAPSE_START)
            shape = doc.InlineShapes.AddPicture(
                FileName=edit.path,
                LinkToFile=False,
                SaveWithDocument=True,
                Range=rng,
            )
            if edit.width_points is not None:
                shape.Width = float(edit.width_points)
            if edit.height_points is not None:
                shape.Height = float(edit.height_points)
            if edit.alt_text is not None:
                shape.AlternativeText = edit.alt_text
            if edit.caption:
                shape.Range.InsertCaption(
                    Label=WD_CAPTION_FIGURE,
                    Title=edit.caption,
                    Position=WD_CAPTION_POSITION_BELOW,
                )
        elif isinstance(edit, InsertHyperlinkEdit):
            if edit.display_text is not None:
                rng.Text = edit.display_text
            elif int(rng.Start) == int(rng.End):
                rng.Text = edit.address
            doc.Hyperlinks.Add(
                Anchor=rng,
                Address=edit.address,
                ScreenTip=edit.tooltip or "",
            )
        elif isinstance(edit, SetHeaderFooterEdit):
            section = doc.Sections(edit.section_index)
            collection = section.Headers if edit.kind == "header" else section.Footers
            item = collection(HEADER_FOOTER_TO_WORD[edit.variant])
            item.LinkToPrevious = bool(edit.link_to_previous)
            item.Range.Text = edit.text
        elif isinstance(edit, InsertBreakEdit):
            rng.Collapse(WD_COLLAPSE_START)
            rng.InsertBreak(BREAK_TO_WORD[edit.break_type])
        elif isinstance(edit, SetPageLayoutEdit):
            setup = doc.Sections(edit.section_index).PageSetup
            if edit.orientation is not None:
                setup.Orientation = (
                    WD_ORIENT_LANDSCAPE if edit.orientation == "landscape" else WD_ORIENT_PORTRAIT
                )
            for model_name, com_name in (
                ("top_margin", "TopMargin"),
                ("bottom_margin", "BottomMargin"),
                ("left_margin", "LeftMargin"),
                ("right_margin", "RightMargin"),
                ("header_distance", "HeaderDistance"),
                ("footer_distance", "FooterDistance"),
            ):
                value = getattr(edit, model_name)
                if value is not None:
                    setattr(setup, com_name, float(value))
        elif isinstance(edit, InsertTocEdit):
            rng.Collapse(WD_COLLAPSE_START)
            doc.TablesOfContents.Add(
                Range=rng,
                UseHeadingStyles=True,
                UpperHeadingLevel=edit.upper_heading_level,
                LowerHeadingLevel=edit.lower_heading_level,
                UseHyperlinks=edit.hyperlinks,
                HidePageNumbersInWeb=True,
            )
        elif isinstance(edit, UpdateTocEdit):
            if edit.toc_index:
                doc.TablesOfContents(edit.toc_index).Update()
            else:
                for index in range(1, int(doc.TablesOfContents.Count) + 1):
                    doc.TablesOfContents(index).Update()
        elif isinstance(edit, AddNoteEdit):
            rng.Collapse(WD_COLLAPSE_START)
            collection = doc.Footnotes if edit.note_kind == "footnote" else doc.Endnotes
            collection.Add(Range=rng, Text=edit.text)
        elif isinstance(edit, InsertFieldEdit):
            rng.Collapse(WD_COLLAPSE_START)
            doc.Fields.Add(
                Range=rng,
                Type=WD_FIELD_EMPTY,
                Text=self._field_code(edit),
                PreserveFormatting=True,
            )
        elif isinstance(edit, InsertCaptionEdit):
            rng.InsertCaption(
                Label=CAPTION_TO_WORD[edit.label],
                Title=edit.title,
                Position=(
                    WD_CAPTION_POSITION_ABOVE
                    if edit.position == "above"
                    else WD_CAPTION_POSITION_BELOW
                ),
            )
        elif isinstance(edit, UpdateFieldsEdit):
            if edit.scope == "main":
                doc.Fields.Update()
            else:
                self._update_all_fields(doc)
        else:  # pragma: no cover - discriminated union prevents this
            raise ValidationError(f"Unsupported edit operation: {type(edit).__name__}")

    def apply_edits(
        self,
        *,
        document_id: str,
        snapshot_token: str | None = None,
        edits: list[Any],
        dry_run: bool = False,
        confirm_destructive: bool = False,
    ) -> ApplyEditsResult:
        if not edits:
            raise ValidationError("At least one edit operation is required")
        if len(edits) > 100:
            raise ValidationError("A batch may contain at most 100 edit operations")
        entry = self._entry(document_id)
        self._require_writeable(entry)
        current_snapshot = self._validate_snapshot(entry, snapshot_token)

        destructive = any(isinstance(edit, (DeleteRangeEdit, ReplaceTextEdit)) for edit in edits)
        if destructive and not dry_run and not confirm_destructive:
            raise ConfirmationRequiredError(
                "Deleting or replacing content requires confirm_destructive=true; use dry_run first"
            )

        prepared = [self._prepare_edit(entry, edit) for edit in edits]
        summaries = [
            ChangeSummary(
                operation_index=index,
                operation_type=item.edit.type,
                description=item.description,
                affected_count=item.affected_count,
            )
            for index, item in enumerate(prepared)
        ]
        if dry_run:
            return ApplyEditsResult(
                document=self._document_ref(entry, snapshot_token=current_snapshot),
                dry_run=True,
                changes=summaries,
            )

        batch_id = f"batch_{uuid.uuid4().hex}"
        app = self._get_app(create=False)
        undo_started = False
        applied = 0
        try:
            app.UndoRecord.StartCustomRecord(f"Office MCP {batch_id[-8:]}")
            undo_started = True
            for item in prepared:
                self._apply_prepared(entry, item)
                applied += 1
        except Exception as exc:
            if undo_started:
                try:
                    app.UndoRecord.EndCustomRecord()
                    undo_started = False
                    if applied:
                        entry.document.Undo(1)
                except Exception:
                    LOGGER.exception(
                        "Failed to roll back %s edit batch %s",
                        self._application_name(),
                        batch_id,
                    )
            if isinstance(exc, (ValidationError, DocumentReadOnlyError)):
                raise
            raise self._translate_com_error(exc, "apply the edit batch") from exc
        finally:
            if undo_started:
                app.UndoRecord.EndCustomRecord()

        entry.server_revision += 1
        entry.last_batch_id = batch_id
        next_snapshot = self._acknowledge_snapshot(entry)
        entry.last_batch_snapshot = next_snapshot
        return ApplyEditsResult(
            document=self._document_ref(entry, snapshot_token=next_snapshot),
            dry_run=False,
            batch_id=batch_id,
            changes=summaries,
        )

    # -- persistence, close, and undo ----------------------------------------

    def save_document(
        self,
        *,
        document_id: str,
        path: str | None = None,
        confirm_overwrite: bool = False,
    ) -> SaveResult:
        entry = self._entry(document_id)
        self._require_writeable(entry)
        doc = entry.document
        current_path = self._document_path(doc)
        if path is None:
            if current_path is None:
                raise ValidationError("Unsaved documents require an explicit output path")
            target = Path(current_path)
        else:
            target = resolve_local_path(
                path,
                allowed_extensions=WORD_SAVE_EXTENSIONS,
                must_exist=False,
                label="save path",
            )
        if target.exists() and not confirm_overwrite:
            raise ConfirmationRequiredError(
                f"Saving would overwrite {target}; pass confirm_overwrite=true"
            )
        save_format, format_name = SAVE_FORMATS[target.suffix.lower()]
        app = self._get_app(create=False)
        old_alerts = app.DisplayAlerts
        try:
            app.DisplayAlerts = WD_ALERTS_NONE
            if current_path and os.path.normcase(str(Path(current_path).resolve(strict=False))) == os.path.normcase(str(target)):
                doc.Save()
            else:
                doc.SaveAs2(FileName=str(target), FileFormat=save_format, AddToRecentFiles=False)
        except Exception as exc:
            raise self._translate_com_error(exc, f"save {target.name}") from exc
        finally:
            try:
                app.DisplayAlerts = old_alerts
            except Exception:
                pass
        entry.server_revision += 1
        next_snapshot = self._acknowledge_snapshot(entry)
        return SaveResult(
            document=self._document_ref(entry, snapshot_token=next_snapshot),
            path=str(target),
            format=format_name,
        )

    def export_pdf(
        self,
        *,
        document_id: str,
        output_path: str,
        confirm_overwrite: bool = False,
    ) -> ExportResult:
        entry = self._entry(document_id)
        target = resolve_local_path(
            output_path,
            allowed_extensions=PDF_EXTENSIONS,
            must_exist=False,
            label="PDF output path",
        )
        if target.exists() and not confirm_overwrite:
            raise ConfirmationRequiredError(
                f"Export would overwrite {target}; pass confirm_overwrite=true"
            )
        try:
            entry.document.ExportAsFixedFormat(
                OutputFileName=str(target),
                ExportFormat=WD_EXPORT_FORMAT_PDF,
                OpenAfterExport=False,
                OptimizeFor=0,
            )
        except Exception as exc:
            raise self._translate_com_error(exc, f"export {target.name}") from exc
        next_snapshot = self._acknowledge_snapshot(entry)
        return ExportResult(
            document=self._document_ref(entry, snapshot_token=next_snapshot),
            output_path=str(target),
        )

    def close_document(
        self,
        *,
        document_id: str,
        disposition: str = "require_clean",
        confirm_destructive: bool = False,
    ) -> CloseResult:
        entry = self._entry(document_id)
        closed_document_id = entry.document_id
        doc = entry.document
        if disposition not in {"require_clean", "save", "discard"}:
            raise ValidationError("disposition must be require_clean, save, or discard")
        is_saved = bool(doc.Saved)
        if not is_saved and disposition == "require_clean":
            raise ConfirmationRequiredError(
                "Document has unsaved changes; choose save or discard explicitly"
            )
        if not is_saved and disposition in {"save", "discard"} and not confirm_destructive:
            raise ConfirmationRequiredError(
                f"Closing with {disposition} requires confirm_destructive=true"
            )
        if disposition == "save" and self._document_path(doc) is None:
            raise ValidationError("Save the new document to a path before closing it")

        try:
            if disposition == "save":
                doc.Close(SaveChanges=WD_SAVE_CHANGES)
            else:
                doc.Close(SaveChanges=WD_DO_NOT_SAVE_CHANGES)
        except Exception as exc:
            raise self._translate_com_error(exc, "close the document") from exc
        self._documents.pop(closed_document_id, None)

        # WPS is more sensitive than Word to a document proxy surviving an
        # immediate application Quit. Drop our last proxy before asking the
        # server-owned application to exit, especially when callers close and
        # reopen a document in the same worker process.
        entry.document = None
        doc = None

        application_quit = False
        app = self._app
        provider = self._provider
        if self._app_owned and app is not None:
            try:
                if int(app.Documents.Count) == 0:
                    if provider is not None and provider.name == WPS_PROVIDER.name:
                        # Keep a server-owned WPS instance for this worker's
                        # lifetime. Its ROT entry is removed asynchronously on
                        # Quit, so closing and immediately reopening otherwise
                        # races a stale COM proxy.
                        app.Visible = False
                    else:
                        app.Quit(SaveChanges=WD_DO_NOT_SAVE_CHANGES)
                        self._app = None
                        self._app_owned = False
                        application_quit = True
            except Exception:
                pass
        if application_quit:
            app = None
        return CloseResult(
            document_id=closed_document_id,
            closed=True,
            application_quit=application_quit,
        )

    def undo_last_batch(
        self,
        *,
        document_id: str,
        batch_id: str,
        snapshot_token: str | None = None,
    ) -> UndoResult:
        entry = self._entry(document_id)
        self._require_writeable(entry)
        if entry.last_batch_id != batch_id:
            raise ValidationError("batch_id is not the most recent Office MCP edit batch")
        current_snapshot = self._validate_snapshot(entry, snapshot_token)
        if entry.last_batch_snapshot != current_snapshot:
            raise StaleSnapshotError(
                "Document changed after this batch; refusing to undo a possible user edit"
            )
        try:
            entry.document.Undo(1)
        except Exception as exc:
            raise self._translate_com_error(exc, "undo the edit batch") from exc
        undone = entry.last_batch_id
        entry.server_revision += 1
        entry.last_batch_id = None
        entry.last_batch_snapshot = None
        next_snapshot = self._acknowledge_snapshot(entry)
        return UndoResult(
            document=self._document_ref(entry, snapshot_token=next_snapshot),
            undone_batch_id=undone,
        )

    def shutdown(self) -> None:
        """Release COM references without taking ownership of user documents."""

        app = self._app
        if app is not None and self._app_owned:
            try:
                unsaved = any(not bool(app.Documents(index).Saved) for index in range(1, int(app.Documents.Count) + 1))
                if int(app.Documents.Count) == 0 or not unsaved:
                    for entry in self._documents.values():
                        entry.document = None
                    self._documents.clear()
                    app.Quit(SaveChanges=WD_DO_NOT_SAVE_CHANGES)
            except Exception:
                LOGGER.debug(
                    "Leaving the server-owned %s instance open during shutdown",
                    self._application_name(),
                )
        self._documents.clear()
        self._app = None
        self._app_owned = False
