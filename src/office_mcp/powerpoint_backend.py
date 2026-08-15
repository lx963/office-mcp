"""Microsoft PowerPoint COM implementation.

The backend is instantiated and used only by its dedicated STA worker.  No COM
proxy is ever returned through the public service boundary.
"""

from __future__ import annotations

import base64
import hashlib
import json
import logging
import os
import platform
import re
import time
import uuid
import winreg
from dataclasses import dataclass
from pathlib import Path
from typing import Any, Iterable

from . import powerpoint_models as pm
from .errors import (
    COMOperationError,
    ConfirmationRequiredError,
    FeatureUnavailableError,
    OfficeMCPError,
    PartialApplyError,
    PowerPointBusyError,
    PowerPointUnavailableError,
    PresentationNotFoundError,
    PresentationReadOnlyError,
    StaleSnapshotError,
    ValidationError,
)
from .security import (
    PDF_EXTENSIONS,
    POWERPOINT_IMAGE_EXTENSIONS,
    POWERPOINT_INPUT_EXTENSIONS,
    POWERPOINT_SAVE_EXTENSIONS,
    POWERPOINT_TEMPLATE_EXTENSIONS,
    POWERPOINT_THEME_EXTENSIONS,
    is_web_or_mail_url,
    resolve_local_directory,
    resolve_local_path,
)

LOGGER = logging.getLogger(__name__)

MSO_FALSE = 0
MSO_TRUE = -1
MSO_AUTOMATION_SECURITY_FORCE_DISABLE = 3
PP_LAYOUT_BLANK = 12
PP_FIXED_FORMAT_PDF = 2
PP_PRINT_ALL = 1
PP_PRINT_SLIDE_RANGE = 2
PP_MOUSE_CLICK = 1
PP_ACTION_HYPERLINK = 7
PP_PLACEHOLDER_BODY = 2

SAVE_FORMATS = {
    ".ppt": (1, "ppt"),
    ".pptx": (24, "pptx"),
    ".pptm": (25, "pptm"),
    ".pot": (5, "pot"),
    ".potx": (26, "potx"),
    ".potm": (27, "potm"),
    ".pps": (7, "pps"),
    ".ppsx": (28, "ppsx"),
    ".ppsm": (29, "ppsm"),
}

SHAPE_TYPES = {
    "rectangle": 1,
    "rounded_rectangle": 5,
    "oval": 9,
    "triangle": 7,
    "diamond": 4,
    "hexagon": 10,
    "chevron": 52,
    "right_arrow": 33,
    "left_arrow": 34,
    "up_arrow": 35,
    "down_arrow": 36,
    "star5": 12,
    "callout": 105,
}
CONNECTOR_TYPES = {"straight": 1, "elbow": 2, "curve": 3}
CHART_TYPES = {
    "column_clustered": 51,
    "column_stacked": 52,
    "bar_clustered": 57,
    "bar_stacked": 58,
    "line": 4,
    "line_markers": 65,
    "area": 1,
    "pie": 5,
    "doughnut": -4120,
    "scatter": -4169,
    "radar": -4151,
    "combo_column_line": 113,
}
CHART_TYPES_REVERSE = {value: key for key, value in CHART_TYPES.items()}
LEGEND_POSITIONS = {"top": -4160, "bottom": -4107, "left": -4131, "right": -4152}
TRANSITIONS = {
    "none": 0,
    "cut": 257,
    "fade": 1793,
    "fade_smoothly": 3849,
    "push_left": 3853,
    "push_right": 3854,
    "push_up": 3855,
    "push_down": 3852,
}
TRANSITIONS_REVERSE = {value: key for key, value in TRANSITIONS.items()}
ANIMATION_EFFECTS = {
    "appear": 1,
    "fade": 10,
    "fly": 2,
    "wipe": 22,
    "zoom": 23,
    "float": 30,
    "split": 16,
    "wheel": 21,
    "grow_shrink": 59,
    "spin": 61,
}
ANIMATION_EFFECTS_REVERSE = {value: key for key, value in ANIMATION_EFFECTS.items()}
ANIMATION_TRIGGERS = {"on_click": 1, "with_previous": 2, "after_previous": 3}
ANIMATION_TRIGGERS_REVERSE = {value: key for key, value in ANIMATION_TRIGGERS.items()}
ALIGNMENTS = {"left": 1, "center": 2, "right": 3, "justify": 4}
DASH_STYLES = {"solid": 1, "dash": 4, "dot": 3, "dash_dot": 5}
ARROW_STYLES = {"none": 1, "triangle": 3, "stealth": 4, "diamond": 5, "oval": 6}
Z_ORDER_COMMANDS = {
    "bring_to_front": 0,
    "send_to_back": 1,
    "bring_forward": 2,
    "send_backward": 3,
}
OUTPUT_TYPES = {
    "slides": 1,
    "handouts_2": 2,
    "handouts_3": 3,
    "handouts_6": 4,
    "notes_pages": 5,
    "outline": 6,
    "handouts_4": 8,
    "handouts_9": 9,
    "handouts_1": 10,
}
DEFAULT_INCLUDE = frozenset({"slides", "shapes", "text", "notes"})
ALLOWED_INCLUDE = frozenset(
    {"slides", "shapes", "text", "tables", "charts", "images", "notes", "animations", "sections"}
)
DESTRUCTIVE_EDITS = (
    pm.ApplyTemplateEdit,
    pm.DeleteSlideEdit,
    pm.SetShapeTextEdit,
    pm.DeleteShapeEdit,
    pm.GroupShapesEdit,
    pm.UngroupShapeEdit,
    pm.MergeTableCellsEdit,
    pm.SplitTableCellEdit,
    pm.DeleteLayoutEdit,
    pm.DeleteSectionEdit,
)


@dataclass(slots=True)
class _PresentationEntry:
    presentation_id: str
    presentation: Any
    owned_by_server: bool
    server_revision: int = 0


def _sha256(value: str) -> str:
    return hashlib.sha256(value.encode("utf-8", errors="replace")).hexdigest()


def _encode_cursor(payload: dict[str, Any]) -> str:
    raw = json.dumps(payload, separators=(",", ":"), sort_keys=True).encode("utf-8")
    return base64.urlsafe_b64encode(raw).decode("ascii")


def _decode_cursor(cursor: str) -> dict[str, Any]:
    try:
        value = json.loads(base64.urlsafe_b64decode(cursor.encode("ascii")).decode("utf-8"))
    except Exception as exc:
        raise ValidationError("Invalid pagination cursor") from exc
    if not isinstance(value, dict):
        raise ValidationError("Invalid pagination cursor")
    return value


def _rgb_to_hex(value: int) -> str:
    red = value & 0xFF
    green = (value >> 8) & 0xFF
    blue = (value >> 16) & 0xFF
    return f"#{red:02X}{green:02X}{blue:02X}"


def _hex_to_rgb(value: str) -> int:
    normalized = value.removeprefix("#")
    red, green, blue = (int(normalized[index : index + 2], 16) for index in (0, 2, 4))
    return red | (green << 8) | (blue << 16)


def _as_list(value: Any) -> list[Any]:
    if value is None:
        return []
    if isinstance(value, (list, tuple)):
        if len(value) == 1 and isinstance(value[0], (list, tuple)):
            return list(value[0])
        return list(value)
    return [value]


class PowerPointBackend:
    """PowerPoint object-model adapter; call only from one STA thread."""

    def __init__(self) -> None:
        if os.name != "nt":
            raise PowerPointUnavailableError("Office MCP requires Windows")
        try:
            import pythoncom
            import pywintypes
            import win32com.client
        except ImportError as exc:  # pragma: no cover - install problem
            raise PowerPointUnavailableError("pywin32 is not installed", detail=str(exc)) from exc
        self.pythoncom = pythoncom
        self.pywintypes = pywintypes
        self.win32com = win32com.client
        self._app: Any | None = None
        self._app_owned = False
        self._excel_app: Any | None = None
        self._excel_owned = False
        self._presentations: dict[str, _PresentationEntry] = {}

    # -- application and presentation lifecycle ---------------------------

    def _registration(self) -> tuple[bool, bool, str | None, str | None, str | None]:
        powerpoint_registered = excel_registered = False
        version = product = office_platform = None
        try:
            with winreg.OpenKey(winreg.HKEY_CLASSES_ROOT, r"PowerPoint.Application\CLSID") as key:
                powerpoint_registered = bool(winreg.QueryValueEx(key, None)[0])
        except OSError:
            pass
        try:
            with winreg.OpenKey(winreg.HKEY_CLASSES_ROOT, r"Excel.Application\CLSID") as key:
                excel_registered = bool(winreg.QueryValueEx(key, None)[0])
        except OSError:
            pass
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
        return powerpoint_registered, excel_registered, version, product, office_platform

    def _attach_running_app(self) -> Any | None:
        if self._app is not None:
            try:
                _ = self._app.Version
                return self._app
            except Exception:
                self._app = None
                self._app_owned = False
        try:
            self._app = self.win32com.GetActiveObject("PowerPoint.Application")
            self._app_owned = False
            return self._app
        except Exception:
            return None

    def _get_app(self, *, create: bool) -> Any:
        app = self._attach_running_app()
        if app is None and create:
            try:
                app = self.win32com.DispatchEx("PowerPoint.Application")
                app.Visible = MSO_TRUE
            except Exception as exc:
                raise PowerPointUnavailableError(
                    "Microsoft PowerPoint could not be started", detail=self._com_message(exc)
                ) from exc
            self._app = app
            self._app_owned = True
        if app is None:
            raise PowerPointUnavailableError("Microsoft PowerPoint is not currently running")
        return app

    def _get_excel_app(self, *, create: bool) -> Any:
        if self._excel_app is not None:
            try:
                _ = self._excel_app.Version
                return self._excel_app
            except Exception:
                self._excel_app = None
                self._excel_owned = False
        try:
            self._excel_app = self.win32com.GetActiveObject("Excel.Application")
            self._excel_owned = False
            return self._excel_app
        except Exception:
            pass
        if not create:
            raise FeatureUnavailableError("Microsoft Excel is not currently running")
        try:
            self._excel_app = self.win32com.DispatchEx("Excel.Application")
            self._excel_app.Visible = False
            self._excel_app.DisplayAlerts = False
            self._excel_owned = True
            return self._excel_app
        except Exception as exc:
            raise FeatureUnavailableError(
                "Microsoft Excel could not be started for embedded chart data",
                detail=self._com_message(exc),
            ) from exc

    def _com_message(self, exc: BaseException) -> str:
        if isinstance(exc, self.pywintypes.com_error):
            hresult = getattr(exc, "hresult", None)
            text = getattr(exc, "strerror", None) or str(exc)
            if hresult in (-2147418111, -2147417846):
                return f"PowerPoint is busy or displaying a modal dialog: {text}"
            return text
        return str(exc)

    def _translate_com_error(self, exc: BaseException, action: str) -> COMOperationError:
        message = self._com_message(exc)
        if "busy" in message.lower() or "modal" in message.lower():
            return PowerPointBusyError(f"PowerPoint could not {action}", detail=message)
        return COMOperationError(f"PowerPoint could not {action}", detail=message)

    def _presentation_path(self, presentation: Any) -> str | None:
        try:
            path = str(presentation.Path)
            return str(Path(path) / str(presentation.Name)) if path else None
        except Exception:
            return None

    def _presentation_key(self, presentation: Any) -> str:
        path = self._presentation_path(presentation)
        if path:
            return f"path:{os.path.normcase(os.path.abspath(path))}"
        try:
            # PowerPoint assigns unique names such as Presentation1 to unsaved
            # presentations. COM proxy reprs are not stable across calls.
            return f"unsaved:{presentation.Name}"
        except Exception:
            return f"unsaved:{uuid.uuid4()}"

    def _register_presentation(self, presentation: Any) -> _PresentationEntry:
        key = self._presentation_key(presentation)
        for entry in self._presentations.values():
            try:
                if self._presentation_key(entry.presentation) == key:
                    return entry
            except Exception:
                continue
        entry = _PresentationEntry(
            presentation_id=f"pres_{uuid.uuid4().hex}",
            presentation=presentation,
            owned_by_server=self._app_owned,
        )
        self._presentations[entry.presentation_id] = entry
        return entry

    def _active_entry(self) -> _PresentationEntry:
        app = self._get_app(create=False)
        try:
            presentation = app.ActivePresentation
            if presentation is None:
                raise RuntimeError("no active presentation")
        except Exception as exc:
            raise PresentationNotFoundError("PowerPoint has no active presentation") from exc
        return self._register_presentation(presentation)

    def _entry(self, presentation_id: str) -> _PresentationEntry:
        if presentation_id == "active":
            return self._active_entry()
        entry = self._presentations.get(presentation_id)
        if entry is None:
            self._register_open_presentations()
            entry = self._presentations.get(presentation_id)
        if entry is None:
            raise PresentationNotFoundError(f"Unknown presentation_id: {presentation_id}")
        try:
            _ = entry.presentation.Name
        except Exception as exc:
            self._presentations.pop(presentation_id, None)
            raise PresentationNotFoundError(
                f"Presentation is no longer open: {presentation_id}"
            ) from exc
        return entry

    def _register_open_presentations(self) -> None:
        app = self._attach_running_app()
        if app is None:
            return
        stale = set(self._presentations)
        try:
            for index in range(1, int(app.Presentations.Count) + 1):
                entry = self._register_presentation(app.Presentations(index))
                stale.discard(entry.presentation_id)
        except Exception:
            return
        for presentation_id in stale:
            try:
                _ = self._presentations[presentation_id].presentation.Name
            except Exception:
                self._presentations.pop(presentation_id, None)

    def _is_active(self, presentation: Any) -> bool:
        try:
            return self._presentation_key(self._get_app(create=False).ActivePresentation) == self._presentation_key(
                presentation
            )
        except Exception:
            return False

    def status(self) -> pm.PowerPointStatus:
        registered, excel_registered, version, product, office_platform = self._registration()
        app = self._attach_running_app()
        active_id = active_name = None
        if app is not None:
            try:
                version = str(app.Version)
                presentation = app.ActivePresentation
                if presentation is not None:
                    entry = self._register_presentation(presentation)
                    active_id = entry.presentation_id
                    active_name = str(presentation.Name)
            except Exception:
                pass
        major = 0
        try:
            major = int(str(version or "0").split(".", 1)[0])
        except (TypeError, ValueError):
            pass
        return pm.PowerPointStatus(
            supported_platform=platform.system() == "Windows",
            powerpoint_registered=registered,
            powerpoint_running=app is not None,
            powerpoint_version=version,
            office_product=product,
            office_platform=office_platform,
            excel_registered=excel_registered,
            active_presentation_id=active_id,
            active_presentation_name=active_name,
            capabilities=pm.PowerPointCapabilities(
                embedded_chart_data=excel_registered,
                svg_images=major >= 16,
            ),
            message=(
                "PowerPoint is ready"
                if registered
                else "Microsoft PowerPoint is not registered for COM automation"
            ),
        )

    def list_presentations(self) -> pm.PresentationList:
        self._register_open_presentations()
        presentations: list[pm.PresentationRef] = []
        for entry in list(self._presentations.values()):
            try:
                presentations.append(self._presentation_ref(entry))
            except PresentationNotFoundError:
                self._presentations.pop(entry.presentation_id, None)
        presentations.sort(key=lambda item: (not item.active, item.name.lower()))
        return pm.PresentationList(presentations=presentations)

    def open_presentation(self, *, path: str, read_only: bool = False) -> pm.PresentationRef:
        resolved = resolve_local_path(
            path,
            allowed_extensions=POWERPOINT_INPUT_EXTENSIONS,
            must_exist=True,
            label="presentation path",
        )
        app = self._get_app(create=True)
        normalized = os.path.normcase(str(resolved))
        for index in range(1, int(app.Presentations.Count) + 1):
            presentation = app.Presentations(index)
            existing = self._presentation_path(presentation)
            if existing and os.path.normcase(str(Path(existing).resolve(strict=False))) == normalized:
                try:
                    presentation.Windows(1).Activate()
                except Exception:
                    pass
                return self._presentation_ref(self._register_presentation(presentation))

        old_security = None
        try:
            old_security = app.AutomationSecurity
            app.AutomationSecurity = MSO_AUTOMATION_SECURITY_FORCE_DISABLE
            presentation = app.Presentations.Open(
                FileName=str(resolved),
                ReadOnly=MSO_TRUE if read_only else MSO_FALSE,
                Untitled=MSO_FALSE,
                WithWindow=MSO_TRUE,
            )
        except Exception as exc:
            raise self._translate_com_error(exc, f"open {resolved.name}") from exc
        finally:
            if old_security is not None:
                try:
                    app.AutomationSecurity = old_security
                except Exception:
                    pass
        entry = self._register_presentation(presentation)
        entry.owned_by_server = True
        return self._presentation_ref(entry)

    def create_presentation(self, *, template_path: str | None = None) -> pm.PresentationRef:
        app = self._get_app(create=True)
        try:
            if template_path:
                template = resolve_local_path(
                    template_path,
                    allowed_extensions=POWERPOINT_TEMPLATE_EXTENSIONS,
                    must_exist=True,
                    label="template path",
                )
                old_security = app.AutomationSecurity
                try:
                    app.AutomationSecurity = MSO_AUTOMATION_SECURITY_FORCE_DISABLE
                    presentation = app.Presentations.Open(
                        FileName=str(template),
                        ReadOnly=MSO_FALSE,
                        Untitled=MSO_TRUE,
                        WithWindow=MSO_TRUE,
                    )
                finally:
                    app.AutomationSecurity = old_security
            else:
                presentation = app.Presentations.Add(WithWindow=MSO_TRUE)
                while int(presentation.Slides.Count):
                    presentation.Slides(1).Delete()
                presentation.PageSetup.SlideWidth = 960.0
                presentation.PageSetup.SlideHeight = 540.0
        except Exception as exc:
            raise self._translate_com_error(exc, "create a presentation") from exc
        entry = self._register_presentation(presentation)
        entry.owned_by_server = True
        return self._presentation_ref(entry)

    # -- identity, snapshots, and reads -------------------------------------

    def _design_id(self, design: Any) -> str:
        index = int(design.Index)
        name = str(design.Name)
        return f"design_{index}_{_sha256(name)[:10]}"

    def _layout_id(self, layout: Any) -> str:
        design_id = self._design_id(layout.Design)
        return f"layout_{design_id}_{int(layout.Index)}_{_sha256(str(layout.Name))[:10]}"

    def _slide_fingerprint(self, slide: Any) -> str:
        value = {
            "id": int(slide.SlideID),
            "name": str(slide.Name),
            "index": int(slide.SlideIndex),
            "shapes": [self._shape_state(slide.Shapes(index)) for index in range(1, int(slide.Shapes.Count) + 1)],
        }
        return _sha256(json.dumps(value, sort_keys=True, default=str))

    def _shape_state(self, shape: Any) -> dict[str, Any]:
        state: dict[str, Any] = {
            "id": int(shape.Id),
            "name": str(shape.Name),
            "type": int(shape.Type),
            "geometry": [
                round(float(shape.Left), 3),
                round(float(shape.Top), 3),
                round(float(shape.Width), 3),
                round(float(shape.Height), 3),
                round(float(shape.Rotation), 3),
            ],
        }
        try:
            state["alt"] = str(shape.AlternativeText)
        except Exception:
            pass
        try:
            if int(shape.HasTextFrame) == MSO_TRUE and int(shape.TextFrame.HasText) == MSO_TRUE:
                state["text"] = str(shape.TextFrame.TextRange.Text)
        except Exception:
            pass
        try:
            if int(shape.HasTable) == MSO_TRUE:
                table = shape.Table
                state["table"] = [
                    [str(table.Cell(row, col).Shape.TextFrame.TextRange.Text) for col in range(1, int(table.Columns.Count) + 1)]
                    for row in range(1, int(table.Rows.Count) + 1)
                ]
        except Exception:
            pass
        try:
            if int(shape.HasChart) == MSO_TRUE:
                chart = shape.Chart
                state["chart_type"] = int(chart.ChartType)
                state["chart_series"] = [
                    [str(chart.SeriesCollection(index).Name), _as_list(chart.SeriesCollection(index).Values)]
                    for index in range(1, int(chart.SeriesCollection().Count) + 1)
                ]
        except Exception:
            pass
        try:
            if int(shape.Type) == 6:
                state["children"] = [
                    self._shape_state(shape.GroupItems(index))
                    for index in range(1, int(shape.GroupItems.Count) + 1)
                ]
        except Exception:
            pass
        return state

    def _notes_text(self, slide: Any) -> str:
        values: list[str] = []
        try:
            shapes = slide.NotesPage.Shapes
            for index in range(1, int(shapes.Count) + 1):
                shape = shapes(index)
                try:
                    if int(shape.PlaceholderFormat.Type) != PP_PLACEHOLDER_BODY:
                        continue
                    if int(shape.HasTextFrame) == MSO_TRUE:
                        values.append(str(shape.TextFrame.TextRange.Text))
                except Exception:
                    continue
        except Exception:
            return ""
        return "\n".join(value for value in values if value)

    def _animations_state(self, slide: Any) -> list[list[Any]]:
        values: list[list[Any]] = []
        try:
            sequence = slide.TimeLine.MainSequence
            for index in range(1, int(sequence.Count) + 1):
                effect = sequence(index)
                shape_id = None
                try:
                    shape_id = int(effect.Shape.Id)
                except Exception:
                    pass
                values.append(
                    [
                        shape_id,
                        int(effect.EffectType),
                        int(effect.Timing.TriggerType),
                        round(float(effect.Timing.Duration), 3),
                        round(float(effect.Timing.TriggerDelayTime), 3),
                    ]
                )
        except Exception:
            pass
        return values

    def _snapshot_token(self, entry: _PresentationEntry) -> str:
        presentation = entry.presentation
        try:
            state = {
                "slides": [
                    {
                        "id": int(presentation.Slides(index).SlideID),
                        "name": str(presentation.Slides(index).Name),
                        "hidden": int(presentation.Slides(index).SlideShowTransition.Hidden),
                        "layout": self._layout_id(presentation.Slides(index).CustomLayout),
                        "shapes": [
                            self._shape_state(presentation.Slides(index).Shapes(shape_index))
                            for shape_index in range(1, int(presentation.Slides(index).Shapes.Count) + 1)
                        ],
                        "notes": self._notes_text(presentation.Slides(index)),
                        "animations": self._animations_state(presentation.Slides(index)),
                    }
                    for index in range(1, int(presentation.Slides.Count) + 1)
                ],
                "page": [float(presentation.PageSetup.SlideWidth), float(presentation.PageSetup.SlideHeight)],
                "layouts": [
                    [
                        self._layout_id(presentation.Designs(design_index).SlideMaster.CustomLayouts(layout_index)),
                        str(presentation.Designs(design_index).SlideMaster.CustomLayouts(layout_index).Name),
                    ]
                    for design_index in range(1, int(presentation.Designs.Count) + 1)
                    for layout_index in range(
                        1, int(presentation.Designs(design_index).SlideMaster.CustomLayouts.Count) + 1
                    )
                ],
                "saved": bool(presentation.Saved),
                "revision": entry.server_revision,
            }
        except Exception as exc:
            raise self._translate_com_error(exc, "read the presentation state") from exc
        return _sha256(json.dumps(state, sort_keys=True, default=str))

    def _presentation_ref(self, entry: _PresentationEntry) -> pm.PresentationRef:
        presentation = entry.presentation
        try:
            return pm.PresentationRef(
                presentation_id=entry.presentation_id,
                name=str(presentation.Name),
                path=self._presentation_path(presentation),
                active=self._is_active(presentation),
                read_only=bool(presentation.ReadOnly),
                saved=bool(presentation.Saved),
                owned_by_server=entry.owned_by_server,
                slide_count=int(presentation.Slides.Count),
                slide_width_points=float(presentation.PageSetup.SlideWidth),
                slide_height_points=float(presentation.PageSetup.SlideHeight),
                snapshot_token=self._snapshot_token(entry),
            )
        except Exception as exc:
            if isinstance(exc, COMOperationError):
                raise
            raise PresentationNotFoundError("Presentation is no longer available") from exc

    def _slide_locator(self, entry: _PresentationEntry, slide: Any) -> pm.SlideLocator:
        return pm.SlideLocator(
            presentation_id=entry.presentation_id,
            slide_id=int(slide.SlideID),
            index=int(slide.SlideIndex),
            fingerprint=self._slide_fingerprint(slide),
        )

    def _shape_locator(
        self, entry: _PresentationEntry, shape: Any, *, canvas_kind: str, canvas_id: str
    ) -> pm.ShapeLocator:
        state = self._shape_state(shape)
        return pm.ShapeLocator(
            presentation_id=entry.presentation_id,
            canvas_kind=canvas_kind,
            canvas_id=str(canvas_id),
            shape_id=int(shape.Id),
            name=str(shape.Name),
            fingerprint=_sha256(json.dumps(state, sort_keys=True, default=str)),
        )

    def _property_value(self, presentation: Any, name: str) -> str | None:
        try:
            value = presentation.BuiltInDocumentProperties(name).Value
            return str(value) if value is not None else None
        except Exception:
            return None

    def _section_name(self, presentation: Any, slide_index: int) -> str | None:
        try:
            sections = presentation.SectionProperties
            section_index = int(sections.SectionIndex(slide_index))
            return str(sections.Name(section_index)) if section_index > 0 else None
        except Exception:
            return None

    def _fill_snapshot(self, fill: Any) -> pm.ColorFill | None:
        try:
            visible = int(fill.Visible) == MSO_TRUE
            color = _rgb_to_hex(int(fill.ForeColor.RGB)) if visible else None
            return pm.ColorFill(color_hex=color, transparency=float(fill.Transparency), visible=visible)
        except Exception:
            return None

    def _line_snapshot(self, line: Any) -> pm.LineFormat | None:
        try:
            visible = int(line.Visible) == MSO_TRUE
            return pm.LineFormat(
                color_hex=_rgb_to_hex(int(line.ForeColor.RGB)) if visible else None,
                transparency=float(line.Transparency),
                width_points=float(line.Weight),
                visible=visible,
            )
        except Exception:
            return None

    def _table_snapshot(self, shape: Any) -> pm.TableSnapshot | None:
        try:
            if int(shape.HasTable) != MSO_TRUE:
                return None
            table = shape.Table
            rows, columns = int(table.Rows.Count), int(table.Columns.Count)
            cells = [
                [str(table.Cell(row, column).Shape.TextFrame.TextRange.Text) for column in range(1, columns + 1)]
                for row in range(1, rows + 1)
            ]
            return pm.TableSnapshot(rows=rows, columns=columns, cells=cells)
        except Exception:
            return None

    def _chart_snapshot(self, shape: Any) -> pm.ChartSnapshot | None:
        try:
            if int(shape.HasChart) != MSO_TRUE:
                return None
            chart = shape.Chart
            title = str(chart.ChartTitle.Text) if bool(chart.HasTitle) else None
            series: list[pm.ChartSeriesSnapshot] = []
            categories: list[str] = []
            for index in range(1, int(chart.SeriesCollection().Count) + 1):
                item = chart.SeriesCollection(index)
                if not categories:
                    categories = [str(value) for value in _as_list(item.XValues)]
                series.append(
                    pm.ChartSeriesSnapshot(
                        name=str(item.Name),
                        values=[value if isinstance(value, (int, float, str)) else None for value in _as_list(item.Values)],
                    )
                )
            return pm.ChartSnapshot(
                chart_type=CHART_TYPES_REVERSE.get(int(chart.ChartType), str(int(chart.ChartType))),
                title=title,
                categories=categories,
                series=series,
            )
        except Exception:
            return None

    def _shape_snapshot(
        self,
        entry: _PresentationEntry,
        shape: Any,
        *,
        canvas_kind: str,
        canvas_id: str,
        include: set[str],
    ) -> pm.ShapeSnapshot:
        text = None
        if "text" in include:
            try:
                if int(shape.HasTextFrame) == MSO_TRUE and int(shape.TextFrame.HasText) == MSO_TRUE:
                    text = str(shape.TextFrame.TextRange.Text)
            except Exception:
                pass
        children: list[pm.ShapeSnapshot] = []
        try:
            if int(shape.Type) == 6:
                children = [
                    self._shape_snapshot(
                        entry,
                        shape.GroupItems(index),
                        canvas_kind=canvas_kind,
                        canvas_id=canvas_id,
                        include=include,
                    )
                    for index in range(1, int(shape.GroupItems.Count) + 1)
                ]
        except Exception:
            pass
        alt_text = None
        try:
            alt_text = str(shape.AlternativeText) or None
        except Exception:
            pass
        z_order = None
        try:
            z_order = int(shape.ZOrderPosition)
        except Exception:
            pass
        return pm.ShapeSnapshot(
            locator=self._shape_locator(entry, shape, canvas_kind=canvas_kind, canvas_id=canvas_id),
            shape_type=str(int(shape.Type)),
            left=float(shape.Left),
            top=float(shape.Top),
            width=float(shape.Width),
            height=float(shape.Height),
            rotation=float(shape.Rotation),
            z_order=z_order,
            text=text,
            alt_text=alt_text,
            fill=self._fill_snapshot(shape.Fill),
            line=self._line_snapshot(shape.Line),
            table=self._table_snapshot(shape) if "tables" in include else None,
            chart=self._chart_snapshot(shape) if "charts" in include else None,
            children=children,
        )

    def _animation_snapshots(self, slide: Any) -> list[pm.AnimationSnapshot]:
        values: list[pm.AnimationSnapshot] = []
        try:
            sequence = slide.TimeLine.MainSequence
            for index in range(1, int(sequence.Count) + 1):
                effect = sequence(index)
                shape_id = None
                try:
                    shape_id = int(effect.Shape.Id)
                except Exception:
                    pass
                values.append(
                    pm.AnimationSnapshot(
                        index=index,
                        shape_id=shape_id,
                        effect=ANIMATION_EFFECTS_REVERSE.get(int(effect.EffectType), str(int(effect.EffectType))),
                        trigger=ANIMATION_TRIGGERS_REVERSE.get(
                            int(effect.Timing.TriggerType), str(int(effect.Timing.TriggerType))
                        ),
                        duration=float(effect.Timing.Duration),
                        delay=float(effect.Timing.TriggerDelayTime),
                    )
                )
        except Exception:
            pass
        return values

    def _slide_snapshot(
        self, entry: _PresentationEntry, slide: Any, include: set[str]
    ) -> pm.SlideSnapshot:
        layout = slide.CustomLayout
        design = layout.Design
        shapes: list[pm.ShapeSnapshot] = []
        if "shapes" in include:
            canvas_id = str(int(slide.SlideID))
            shapes = [
                self._shape_snapshot(
                    entry,
                    slide.Shapes(index),
                    canvas_kind="slide",
                    canvas_id=canvas_id,
                    include=include,
                )
                for index in range(1, int(slide.Shapes.Count) + 1)
            ]
        transition = None
        try:
            transition = TRANSITIONS_REVERSE.get(
                int(slide.SlideShowTransition.EntryEffect),
                str(int(slide.SlideShowTransition.EntryEffect)),
            )
        except Exception:
            pass
        return pm.SlideSnapshot(
            locator=self._slide_locator(entry, slide),
            name=str(slide.Name),
            hidden=int(slide.SlideShowTransition.Hidden) == MSO_TRUE,
            design_id=self._design_id(design),
            layout_id=self._layout_id(layout),
            layout_name=str(layout.Name),
            section_name=self._section_name(entry.presentation, int(slide.SlideIndex)) if "sections" in include else None,
            notes=self._notes_text(slide) if "notes" in include else None,
            transition=transition,
            shapes=shapes,
            animations=self._animation_snapshots(slide) if "animations" in include else [],
        )

    def read_presentation(
        self,
        *,
        presentation_id: str,
        cursor: str | None = None,
        limit: int = 20,
        include: list[str] | None = None,
    ) -> pm.PresentationSnapshot:
        if not 1 <= limit <= 100:
            raise ValidationError("limit must be between 1 and 100")
        entry = self._entry(presentation_id)
        requested = set(DEFAULT_INCLUDE if include is None else include)
        unknown = requested - ALLOWED_INCLUDE
        if unknown:
            raise ValidationError(f"Unknown include categories: {', '.join(sorted(unknown))}")
        requested.add("slides")
        token = self._snapshot_token(entry)
        offset = 0
        if cursor:
            payload = _decode_cursor(cursor)
            if payload.get("presentation_id") != entry.presentation_id or payload.get("snapshot") != token:
                raise StaleSnapshotError("The presentation changed after this cursor was issued")
            if set(payload.get("include", [])) != requested:
                raise ValidationError("Cursor was issued for a different include set")
            offset = int(payload.get("offset", 0))
        presentation = entry.presentation
        total = int(presentation.Slides.Count)
        end = min(total, offset + limit)
        slides = [
            self._slide_snapshot(entry, presentation.Slides(index), requested)
            for index in range(offset + 1, end + 1)
        ]
        next_cursor = None
        if end < total:
            next_cursor = _encode_cursor(
                {
                    "presentation_id": entry.presentation_id,
                    "snapshot": token,
                    "include": sorted(requested),
                    "offset": end,
                }
            )
        return pm.PresentationSnapshot(
            presentation=self._presentation_ref(entry),
            title=self._property_value(presentation, "Title"),
            author=self._property_value(presentation, "Author"),
            subject=self._property_value(presentation, "Subject"),
            template_name=str(presentation.TemplateName) or None,
            slides=slides,
            next_cursor=next_cursor,
        )

    def inspect_design(self, *, presentation_id: str) -> pm.DesignSnapshot:
        entry = self._entry(presentation_id)
        presentation = entry.presentation
        designs: list[pm.DesignSummary] = []
        for design_index in range(1, int(presentation.Designs.Count) + 1):
            design = presentation.Designs(design_index)
            design_id = self._design_id(design)
            master = design.SlideMaster
            master_shapes = [
                self._shape_snapshot(
                    entry,
                    master.Shapes(index),
                    canvas_kind="master",
                    canvas_id=design_id,
                    include={"shapes", "text", "tables", "charts"},
                )
                for index in range(1, int(master.Shapes.Count) + 1)
            ]
            layouts: list[pm.LayoutSnapshot] = []
            for layout_index in range(1, int(master.CustomLayouts.Count) + 1):
                layout = master.CustomLayouts(layout_index)
                layout_id = self._layout_id(layout)
                layout_shapes = [
                    self._shape_snapshot(
                        entry,
                        layout.Shapes(index),
                        canvas_kind="layout",
                        canvas_id=layout_id,
                        include={"shapes", "text", "tables", "charts"},
                    )
                    for index in range(1, int(layout.Shapes.Count) + 1)
                ]
                layouts.append(
                    pm.LayoutSnapshot(
                        layout_id=layout_id,
                        design_id=design_id,
                        index=layout_index,
                        name=str(layout.Name),
                        preserved=bool(layout.Preserved),
                        shapes=layout_shapes,
                    )
                )
            designs.append(
                pm.DesignSummary(
                    design_id=design_id,
                    index=design_index,
                    name=str(design.Name),
                    template_name=str(presentation.TemplateName) or None,
                    master_shapes=master_shapes,
                    layouts=layouts,
                )
            )
        return pm.DesignSnapshot(presentation=self._presentation_ref(entry), designs=designs)

    def _iter_shape_text(
        self,
        entry: _PresentationEntry,
        shapes: Any,
        *,
        scope: str,
        canvas_kind: str,
        canvas_id: int | str,
        slide: Any | None = None,
    ) -> Iterable[tuple[pm.ShapeLocator | None, pm.SlideLocator | None, str, str]]:
        for index in range(1, int(shapes.Count) + 1):
            shape = shapes(index)
            try:
                if int(shape.Type) == 6:  # msoGroup
                    yield from self._iter_shape_text(
                        entry,
                        shape.GroupItems,
                        scope=scope,
                        canvas_kind=canvas_kind,
                        canvas_id=canvas_id,
                        slide=slide,
                    )
            except Exception:
                pass
            text = ""
            try:
                if int(shape.HasTextFrame) == MSO_TRUE and int(shape.TextFrame.HasText) == MSO_TRUE:
                    text = str(shape.TextFrame.TextRange.Text)
            except Exception:
                continue
            if text:
                yield (
                    self._shape_locator(
                        entry,
                        shape,
                        canvas_kind=canvas_kind,
                        canvas_id=canvas_id,
                    ),
                    self._slide_locator(entry, slide) if slide is not None else None,
                    scope,
                    text,
                )

    @staticmethod
    def _text_occurrences(text: str, query: str, *, match_case: bool, whole_word: bool) -> Iterable[int]:
        flags = 0 if match_case else re.IGNORECASE
        pattern = re.escape(query)
        if whole_word:
            pattern = rf"(?<!\w){pattern}(?!\w)"
        for match in re.finditer(pattern, text, flags):
            yield int(match.start())

    def find(
        self,
        *,
        query: str,
        presentation_id: str,
        scopes: list[str] | None,
        match_case: bool,
        whole_word: bool,
        cursor: str | None,
        limit: int,
    ) -> pm.PowerPointFindResult:
        if not query:
            raise ValidationError("query must not be empty")
        if not 1 <= limit <= 200:
            raise ValidationError("limit must be between 1 and 200")
        requested = set(scopes or ["slides", "notes"])
        allowed = {"slides", "notes", "masters", "layouts"}
        unknown = requested - allowed
        if unknown:
            raise ValidationError(f"unsupported find scopes: {', '.join(sorted(unknown))}")

        entry = self._entry(presentation_id)
        presentation = entry.presentation
        token = self._snapshot_token(entry)
        signature = _sha256(
            json.dumps(
                [query, sorted(requested), match_case, whole_word],
                separators=(",", ":"),
                ensure_ascii=False,
            )
        )
        offset = 0
        if cursor:
            payload = _decode_cursor(cursor)
            if payload.get("presentation_id") != entry.presentation_id or payload.get("signature") != signature:
                raise ValidationError("cursor does not belong to this search")
            if payload.get("snapshot") != token:
                raise StaleSnapshotError("presentation changed after the search cursor was issued")
            offset = int(payload.get("offset", 0))

        sources: list[tuple[pm.ShapeLocator | None, pm.SlideLocator | None, str, str]] = []
        for slide_index in range(1, int(presentation.Slides.Count) + 1):
            slide = presentation.Slides(slide_index)
            if "slides" in requested:
                sources.extend(
                    self._iter_shape_text(
                        entry,
                        slide.Shapes,
                        scope="slide",
                        canvas_kind="slide",
                        canvas_id=int(slide.SlideID),
                        slide=slide,
                    )
                )
            if "notes" in requested:
                notes = self._notes_text(slide)
                if notes:
                    sources.append((None, self._slide_locator(entry, slide), "notes", notes))
        if "masters" in requested or "layouts" in requested:
            for design_index in range(1, int(presentation.Designs.Count) + 1):
                design = presentation.Designs(design_index)
                design_id = self._design_id(design)
                if "masters" in requested:
                    sources.extend(
                        self._iter_shape_text(
                            entry,
                            design.SlideMaster.Shapes,
                            scope="master",
                            canvas_kind="master",
                            canvas_id=design_id,
                        )
                    )
                if "layouts" in requested:
                    layouts = design.SlideMaster.CustomLayouts
                    for layout_index in range(1, int(layouts.Count) + 1):
                        layout = layouts(layout_index)
                        sources.extend(
                            self._iter_shape_text(
                                entry,
                                layout.Shapes,
                                scope="layout",
                                canvas_kind="layout",
                                canvas_id=self._layout_id(layout),
                            )
                        )

        all_matches: list[pm.PowerPointFindMatch] = []
        ordinal = 0
        for shape_locator, slide_locator, scope, text_value in sources:
            for start in self._text_occurrences(
                text_value, query, match_case=match_case, whole_word=whole_word
            ):
                ordinal += 1
                preview_start = max(0, start - 40)
                preview_end = min(len(text_value), start + len(query) + 40)
                all_matches.append(
                    pm.PowerPointFindMatch(
                        shape=shape_locator,
                        slide=slide_locator,
                        scope=scope,
                        span=pm.TextSpan(start=start, length=len(query)),
                        text_preview=text_value[preview_start:preview_end],
                        ordinal=ordinal,
                    )
                )
        end = min(len(all_matches), offset + limit)
        next_cursor = None
        if end < len(all_matches):
            next_cursor = _encode_cursor(
                {
                    "presentation_id": entry.presentation_id,
                    "snapshot": token,
                    "signature": signature,
                    "offset": end,
                }
            )
        return pm.PowerPointFindResult(
            presentation=self._presentation_ref(entry),
            matches=all_matches[offset:end],
            next_cursor=next_cursor,
        )

    def _find_slide(self, presentation: Any, slide_id: int) -> Any:
        try:
            return presentation.Slides.FindBySlideID(int(slide_id))
        except Exception as exc:
            raise PresentationNotFoundError(f"slide {slide_id} is not open in this presentation") from exc

    def _find_design(self, presentation: Any, design_id: str) -> Any:
        for index in range(1, int(presentation.Designs.Count) + 1):
            design = presentation.Designs(index)
            if self._design_id(design) == design_id:
                return design
        raise PresentationNotFoundError(f"design {design_id!r} was not found")

    def _find_layout(self, presentation: Any, layout_id: str) -> Any:
        for design_index in range(1, int(presentation.Designs.Count) + 1):
            layouts = presentation.Designs(design_index).SlideMaster.CustomLayouts
            for layout_index in range(1, int(layouts.Count) + 1):
                layout = layouts(layout_index)
                if self._layout_id(layout) == layout_id:
                    return layout
        raise PresentationNotFoundError(f"layout {layout_id!r} was not found")

    def _resolve_slide(self, entry: _PresentationEntry, selector: pm.SlideSelector, clients: dict[str, Any]) -> Any:
        if isinstance(selector, pm.ClientSlideSelector):
            value = clients.get(selector.client_id)
            if value is None or value[0] != "slide":
                raise ValidationError(f"client slide {selector.client_id!r} is not available")
            return value[1]
        return self._find_slide(entry.presentation, selector.slide_id)

    def _resolve_canvas(
        self, entry: _PresentationEntry, selector: pm.CanvasSelector, clients: dict[str, Any]
    ) -> tuple[Any, str, int | str]:
        if isinstance(selector, pm.SlideCanvasSelector):
            slide = self._resolve_slide(entry, selector.slide, clients)
            return slide, "slide", int(slide.SlideID)
        if isinstance(selector, pm.MasterCanvasSelector):
            design = self._find_design(entry.presentation, selector.design_id)
            return design.SlideMaster, "master", selector.design_id
        layout = self._find_layout(entry.presentation, selector.layout_id)
        return layout, "layout", selector.layout_id

    def _find_shape_in_collection(self, shapes: Any, shape_id: int) -> Any | None:
        for index in range(1, int(shapes.Count) + 1):
            shape = shapes(index)
            if int(shape.Id) == int(shape_id):
                return shape
            try:
                if int(shape.Type) == 6:
                    nested = self._find_shape_in_collection(shape.GroupItems, shape_id)
                    if nested is not None:
                        return nested
            except Exception:
                pass
        return None

    def _canvas_key(self, canvas: Any) -> tuple[str, str]:
        try:
            return "slide", str(int(canvas.SlideID))
        except Exception:
            pass
        try:
            return "layout", self._layout_id(canvas)
        except Exception:
            pass
        try:
            return "master", self._design_id(canvas.Design)
        except Exception as exc:
            raise ValidationError("could not identify a shape canvas") from exc

    def _resolve_shape(self, entry: _PresentationEntry, selector: pm.ShapeSelector, clients: dict[str, Any]) -> Any:
        if isinstance(selector, pm.ClientShapeSelector):
            value = clients.get(selector.client_id)
            if value is None or value[0] != "shape":
                raise ValidationError(f"client shape {selector.client_id!r} is not available")
            return value[1]
        locator = selector.locator
        if locator.presentation_id != entry.presentation_id:
            raise ValidationError("shape locator belongs to another presentation")
        if locator.canvas_kind == "slide":
            canvas = self._find_slide(entry.presentation, int(locator.canvas_id))
        elif locator.canvas_kind == "master":
            canvas = self._find_design(entry.presentation, str(locator.canvas_id)).SlideMaster
        else:
            canvas = self._find_layout(entry.presentation, str(locator.canvas_id))
        shape = self._find_shape_in_collection(canvas.Shapes, locator.shape_id)
        if shape is None:
            raise PresentationNotFoundError(f"shape {locator.shape_id} was not found")
        fingerprint = _sha256(json.dumps(self._shape_state(shape), sort_keys=True, default=str))
        if fingerprint != locator.fingerprint:
            raise StaleSnapshotError(f"shape {locator.shape_id} no longer matches its locator")
        return shape

    @staticmethod
    def _require_writeable(entry: _PresentationEntry) -> None:
        if bool(entry.presentation.ReadOnly):
            raise PresentationReadOnlyError("presentation is read-only")

    def _preflight_edits(
        self, entry: _PresentationEntry, edits: list[pm.PowerPointEditOperation]
    ) -> tuple[list[pm.PowerPointChangeSummary], bool]:
        if not 1 <= len(edits) <= 100:
            raise ValidationError("edits must contain between 1 and 100 operations")
        self._require_writeable(entry)
        client_ids: set[str] = set()
        creates: dict[str, str] = {}
        changes: list[pm.PowerPointChangeSummary] = []
        destructive = False
        for index, edit in enumerate(edits):
            client_id = getattr(edit, "client_id", None)
            for selector in self._selectors_for_edit(edit):
                if isinstance(selector, (pm.ClientSlideSelector, pm.ClientShapeSelector)):
                    expected = "slide" if isinstance(selector, pm.ClientSlideSelector) else "shape"
                    if creates.get(selector.client_id) != expected:
                        raise ValidationError(
                            f"{selector.client_id!r} must refer to an earlier {expected} created in this batch"
                        )
                elif isinstance(selector, pm.ExistingSlideSelector):
                    self._resolve_slide(entry, selector, {})
                elif isinstance(selector, pm.ExistingShapeSelector):
                    self._resolve_shape(entry, selector, {})
            if client_id:
                if client_id in client_ids:
                    raise ValidationError(f"duplicate client_id {client_id!r}")
                client_ids.add(client_id)
                creates[client_id] = (
                    "slide" if isinstance(edit, (pm.AddSlideEdit, pm.DuplicateSlideEdit))
                    else "layout" if isinstance(edit, (pm.AddLayoutEdit, pm.DuplicateLayoutEdit))
                    else "animation" if isinstance(edit, pm.AddAnimationEdit)
                    else "shape"
                )
            canvas = getattr(edit, "canvas", None)
            if isinstance(canvas, pm.MasterCanvasSelector):
                self._find_design(entry.presentation, canvas.design_id)
            elif isinstance(canvas, pm.LayoutCanvasSelector):
                self._find_layout(entry.presentation, canvas.layout_id)
            layout_id = getattr(edit, "layout_id", None)
            if layout_id:
                self._find_layout(entry.presentation, layout_id)
            design_id = getattr(edit, "design_id", None)
            if design_id:
                self._find_design(entry.presentation, design_id)
            if isinstance(edit, (pm.ApplyTemplateEdit, pm.AddImageEdit)):
                extensions = (
                    POWERPOINT_TEMPLATE_EXTENSIONS | POWERPOINT_THEME_EXTENSIONS
                    if isinstance(edit, pm.ApplyTemplateEdit)
                    else POWERPOINT_IMAGE_EXTENSIONS
                )
                label = "template" if isinstance(edit, pm.ApplyTemplateEdit) else "image"
                edit.path = str(
                    resolve_local_path(
                        edit.path, allowed_extensions=extensions, must_exist=True, label=label
                    )
                )
            if isinstance(edit, (pm.AddChartEdit, pm.SetChartDataEdit)) and not self._registration()[1]:
                raise FeatureUnavailableError("chart data editing requires Microsoft Excel")
            if isinstance(edit, pm.SetHyperlinkEdit) and not is_web_or_mail_url(edit.address):
                raise ValidationError("PowerPoint hyperlinks only support http, https, and mailto URLs")
            destructive = destructive or isinstance(edit, DESTRUCTIVE_EDITS)
            changes.append(
                pm.PowerPointChangeSummary(
                    operation_index=index,
                    operation_type=edit.type,
                    description=edit.type.replace("_", " "),
                )
            )
        return changes, destructive

    @staticmethod
    def _selectors_for_edit(edit: pm.PowerPointEditOperation) -> Iterable[Any]:
        for name in ("slide", "shape", "begin_shape", "end_shape"):
            value = getattr(edit, name, None)
            if value is not None:
                yield value
        canvas = getattr(edit, "canvas", None)
        if isinstance(canvas, pm.SlideCanvasSelector):
            yield canvas.slide
        shapes = getattr(edit, "shapes", None)
        if shapes:
            yield from shapes

    @staticmethod
    def _set_fill(fill: Any, value: pm.ColorFill) -> None:
        if value.visible is not None:
            fill.Visible = MSO_TRUE if value.visible else MSO_FALSE
        if value.color_hex is not None:
            fill.Solid()
            fill.ForeColor.RGB = _hex_to_rgb(value.color_hex)
        if value.transparency is not None:
            fill.Transparency = float(value.transparency)

    @staticmethod
    def _set_line(line: Any, value: pm.LineFormat) -> None:
        if value.visible is not None:
            line.Visible = MSO_TRUE if value.visible else MSO_FALSE
        if value.color_hex is not None:
            line.ForeColor.RGB = _hex_to_rgb(value.color_hex)
        if value.transparency is not None:
            line.Transparency = float(value.transparency)
        if value.width_points is not None:
            line.Weight = float(value.width_points)
        if value.dash is not None:
            line.DashStyle = DASH_STYLES[value.dash]
        if value.begin_arrow is not None:
            line.BeginArrowheadStyle = ARROW_STYLES[value.begin_arrow]
        if value.end_arrow is not None:
            line.EndArrowheadStyle = ARROW_STYLES[value.end_arrow]

    @staticmethod
    def _set_text_format(text_range: Any, value: pm.PowerPointTextFormat) -> None:
        font = text_range.Font
        if value.font_name is not None:
            font.Name = value.font_name
        if value.font_size is not None:
            font.Size = float(value.font_size)
        if value.bold is not None:
            font.Bold = MSO_TRUE if value.bold else MSO_FALSE
        if value.italic is not None:
            font.Italic = MSO_TRUE if value.italic else MSO_FALSE
        if value.underline is not None:
            font.Underline = MSO_TRUE if value.underline else MSO_FALSE
        if value.color_hex is not None:
            font.Color.RGB = _hex_to_rgb(value.color_hex)
        if value.language_id is not None:
            font.LanguageID = int(value.language_id)

    @staticmethod
    def _set_paragraph_format(text_range: Any, value: pm.PowerPointParagraphFormat) -> None:
        paragraph = text_range.ParagraphFormat
        if value.alignment is not None:
            paragraph.Alignment = ALIGNMENTS[value.alignment]
        if value.bullet is not None:
            paragraph.Bullet.Visible = MSO_TRUE if value.bullet else MSO_FALSE
        if value.bullet_character is not None:
            paragraph.Bullet.Character = ord(value.bullet_character)
        if value.indent_level is not None:
            text_range.IndentLevel = int(value.indent_level)
        if value.space_before is not None:
            paragraph.SpaceBefore = float(value.space_before)
        if value.space_after is not None:
            paragraph.SpaceAfter = float(value.space_after)
        if value.line_spacing is not None:
            paragraph.SpaceWithin = float(value.line_spacing)

    @staticmethod
    def _set_text_frame(frame: Any, value: pm.TextFrameFormat) -> None:
        for field, com_name in (
            ("margin_left", "MarginLeft"),
            ("margin_right", "MarginRight"),
            ("margin_top", "MarginTop"),
            ("margin_bottom", "MarginBottom"),
        ):
            raw = getattr(value, field)
            if raw is not None:
                setattr(frame, com_name, float(raw))
        if value.word_wrap is not None:
            frame.WordWrap = MSO_TRUE if value.word_wrap else MSO_FALSE
        if value.auto_size is not None:
            frame.AutoSize = {"none": 0, "shape_to_fit_text": 1, "shrink_text": 2}[value.auto_size]
        if value.vertical_anchor is not None:
            frame.VerticalAnchor = {"top": 1, "middle": 3, "bottom": 4}[value.vertical_anchor]

    @staticmethod
    def _set_shape_metadata(shape: Any, *, name: str | None = None, alt_text: str | None = None) -> None:
        if name is not None:
            shape.Name = name
        if alt_text is not None:
            shape.AlternativeText = alt_text

    def _set_chart_data(self, chart: Any, data: pm.ChartData) -> None:
        workbook = None
        try:
            # PowerPoint's ChartData.Workbook contract requires Excel to be
            # running before Activate/Workbook are used.
            self._get_excel_app(create=True)
            chart.ChartData.Activate()
            workbook = chart.ChartData.Workbook
            worksheet = None
            last_error: BaseException | None = None
            for _ in range(20):
                try:
                    worksheet = workbook.Worksheets(1)
                    break
                except self.pywintypes.com_error as exc:
                    last_error = exc
                    self.pythoncom.PumpWaitingMessages()
                    time.sleep(0.1)
            if worksheet is None:
                raise last_error or RuntimeError("embedded chart workbook did not become ready")
            worksheet.Cells.Clear()
            worksheet.Cells(1, 1).Value = "Category"
            for column, series in enumerate(data.series, start=2):
                worksheet.Cells(1, column).Value = series.name
            for row, category in enumerate(data.categories, start=2):
                worksheet.Cells(row, 1).Value = category
                for column, series in enumerate(data.series, start=2):
                    worksheet.Cells(row, column).Value = float(series.values[row - 2])
            end_row = len(data.categories) + 1
            end_column = len(data.series) + 1
            source = worksheet.Range(worksheet.Cells(1, 1), worksheet.Cells(end_row, end_column))
            sheet_name = str(worksheet.Name).replace("'", "''")
            chart.SetSourceData(Source=f"='{sheet_name}'!{str(source.Address)}")
            workbook.Close(SaveChanges=True)
            workbook = None
        except Exception as exc:
            raise self._translate_com_error(exc, "update embedded chart data") from exc
        finally:
            if workbook is not None:
                try:
                    workbook.Close(SaveChanges=True)
                except Exception:
                    LOGGER.warning("Could not close the embedded chart workbook", exc_info=True)

    @staticmethod
    def _format_chart(
        chart: Any,
        *,
        chart_type: str | None = None,
        title: str | None = None,
        legend_position: str | None = None,
        show_data_labels: bool | None = None,
        category_axis_title: str | None = None,
        value_axis_title: str | None = None,
    ) -> None:
        if chart_type is not None:
            chart.ChartType = CHART_TYPES[chart_type]
        if title is not None:
            chart.HasTitle = MSO_TRUE
            chart.ChartTitle.Text = title
        if legend_position is not None:
            if legend_position == "none":
                chart.HasLegend = MSO_FALSE
            else:
                chart.HasLegend = MSO_TRUE
                chart.Legend.Position = LEGEND_POSITIONS[legend_position]
        if show_data_labels is not None:
            series = chart.SeriesCollection()
            for index in range(1, int(series.Count) + 1):
                if show_data_labels:
                    series(index).ApplyDataLabels()
                else:
                    try:
                        series(index).DataLabels().Delete()
                    except Exception:
                        pass
        for axis_type, axis_title in ((1, category_axis_title), (2, value_axis_title)):
            if axis_title is not None:
                axis = chart.Axes(axis_type)
                axis.HasTitle = MSO_TRUE
                axis.AxisTitle.Text = axis_title

    def _created_ref(self, entry: _PresentationEntry, client_id: str, value: tuple[str, Any]) -> pm.CreatedObjectRef:
        kind, obj = value
        if kind == "slide":
            return pm.CreatedObjectRef(client_id=client_id, kind=kind, slide=self._slide_locator(entry, obj))
        if kind == "layout":
            return pm.CreatedObjectRef(client_id=client_id, kind=kind, layout_id=self._layout_id(obj))
        if kind == "animation":
            return pm.CreatedObjectRef(client_id=client_id, kind=kind, animation_index=int(obj.Index))
        parent = obj.Parent
        if hasattr(parent, "SlideID"):
            canvas_kind, canvas_id = "slide", int(parent.SlideID)
        elif hasattr(parent, "MatchingName"):
            canvas_kind, canvas_id = "layout", self._layout_id(parent)
        else:
            canvas_kind = "master"
            canvas_id = self._design_id(parent.Design)
        return pm.CreatedObjectRef(
            client_id=client_id,
            kind=kind,
            shape=self._shape_locator(entry, obj, canvas_kind=canvas_kind, canvas_id=canvas_id),
        )

    def _apply_edit(
        self, entry: _PresentationEntry, edit: pm.PowerPointEditOperation, clients: dict[str, tuple[str, Any]]
    ) -> None:
        presentation = entry.presentation
        if isinstance(edit, pm.SetPageSetupEdit):
            presentation.PageSetup.SlideWidth = edit.width_points
            presentation.PageSetup.SlideHeight = edit.height_points
            if edit.first_slide_number is not None:
                presentation.PageSetup.FirstSlideNumber = edit.first_slide_number
            return
        if isinstance(edit, pm.SetPresentationPropertiesEdit):
            for field, name in (
                ("title", "Title"), ("author", "Author"), ("subject", "Subject"),
                ("keywords", "Keywords"), ("comments", "Comments"),
            ):
                value = getattr(edit, field)
                if value is not None:
                    presentation.BuiltInDocumentProperties(name).Value = value
            return
        if isinstance(edit, pm.ApplyTemplateEdit):
            method_name = "ApplyTheme" if Path(edit.path).suffix.lower() == ".thmx" else "ApplyTemplate"
            if edit.slide_ids:
                for slide_id in edit.slide_ids:
                    getattr(self._find_slide(presentation, slide_id), method_name)(edit.path)
            else:
                getattr(presentation, method_name)(edit.path)
            return
        if isinstance(edit, pm.AddSlideEdit):
            index = edit.index or int(presentation.Slides.Count) + 1
            if index > int(presentation.Slides.Count) + 1:
                raise ValidationError("slide index is beyond the end of the presentation")
            layout = self._find_layout(presentation, edit.layout_id) if edit.layout_id else None
            if layout is None:
                if int(presentation.Designs.Count) and int(presentation.Designs(1).SlideMaster.CustomLayouts.Count):
                    layouts = presentation.Designs(1).SlideMaster.CustomLayouts
                    layout = layouts(int(layouts.Count))
                    slide = presentation.Slides.AddSlide(index, layout)
                else:
                    slide = presentation.Slides.Add(index, PP_LAYOUT_BLANK)
            else:
                slide = presentation.Slides.AddSlide(index, layout)
            if edit.name is not None:
                slide.Name = edit.name
            clients[edit.client_id] = ("slide", slide)
            return
        if isinstance(edit, pm.DuplicateSlideEdit):
            slide = self._resolve_slide(entry, edit.slide, clients)
            duplicate = slide.Duplicate()(1)
            if edit.index is not None:
                duplicate.MoveTo(edit.index)
            clients[edit.client_id] = ("slide", duplicate)
            return
        if isinstance(edit, pm.DeleteSlideEdit):
            self._resolve_slide(entry, edit.slide, clients).Delete()
            return
        if isinstance(edit, pm.MoveSlideEdit):
            self._resolve_slide(entry, edit.slide, clients).MoveTo(edit.index)
            return
        if isinstance(edit, pm.SetSlideHiddenEdit):
            self._resolve_slide(entry, edit.slide, clients).SlideShowTransition.Hidden = (
                MSO_TRUE if edit.hidden else MSO_FALSE
            )
            return
        if isinstance(edit, pm.SetSlideBackgroundEdit):
            slide = self._resolve_slide(entry, edit.slide, clients)
            slide.FollowMasterBackground = MSO_FALSE
            self._set_fill(slide.Background.Fill, edit.fill)
            return
        if isinstance(edit, pm.SetSlideLayoutEdit):
            self._resolve_slide(entry, edit.slide, clients).CustomLayout = self._find_layout(
                presentation, edit.layout_id
            )
            return
        if isinstance(edit, pm.SetSlideTransitionEdit):
            transition = self._resolve_slide(entry, edit.slide, clients).SlideShowTransition
            transition.EntryEffect = TRANSITIONS[edit.effect]
            if edit.duration is not None:
                transition.Duration = edit.duration
            transition.AdvanceOnClick = MSO_TRUE if edit.advance_on_click else MSO_FALSE
            transition.AdvanceOnTime = MSO_TRUE if edit.advance_after_seconds is not None else MSO_FALSE
            if edit.advance_after_seconds is not None:
                transition.AdvanceTime = edit.advance_after_seconds
            return
        if isinstance(edit, pm.SetSpeakerNotesEdit):
            slide = self._resolve_slide(entry, edit.slide, clients)
            for index in range(1, int(slide.NotesPage.Shapes.Count) + 1):
                shape = slide.NotesPage.Shapes(index)
                try:
                    if int(shape.PlaceholderFormat.Type) == PP_PLACEHOLDER_BODY:
                        shape.TextFrame.TextRange.Text = edit.text
                        return
                except Exception:
                    pass
            raise FeatureUnavailableError("this slide has no editable speaker-notes placeholder")
        if isinstance(edit, pm.AddSectionEdit):
            before_index = (
                int(self._resolve_slide(entry, edit.before_slide, clients).SlideIndex)
                if edit.before_slide is not None else int(presentation.Slides.Count) + 1
            )
            presentation.SectionProperties.AddBeforeSlide(before_index, edit.name)
            return
        if isinstance(edit, pm.RenameSectionEdit):
            presentation.SectionProperties.Rename(edit.section_index, edit.name)
            return
        if isinstance(edit, pm.DeleteSectionEdit):
            presentation.SectionProperties.Delete(edit.section_index, edit.delete_slides)
            return
        if isinstance(edit, pm.AddLayoutEdit):
            master = self._find_design(presentation, edit.design_id).SlideMaster
            index = edit.index or int(master.CustomLayouts.Count) + 1
            layout = master.CustomLayouts.Add(index)
            layout.Name = edit.name
            clients[edit.client_id] = ("layout", layout)
            return
        if isinstance(edit, pm.DuplicateLayoutEdit):
            layout = self._find_layout(presentation, edit.layout_id).Duplicate()
            if edit.name is not None:
                layout.Name = edit.name
            clients[edit.client_id] = ("layout", layout)
            return
        if isinstance(edit, pm.RenameLayoutEdit):
            self._find_layout(presentation, edit.layout_id).Name = edit.name
            return
        if isinstance(edit, pm.DeleteLayoutEdit):
            self._find_layout(presentation, edit.layout_id).Delete()
            return

        if isinstance(edit, (pm.AddTextboxEdit, pm.AddShapeEdit, pm.AddConnectorEdit, pm.AddImageEdit,
                             pm.AddTableEdit, pm.AddChartEdit)):
            canvas, _, _ = self._resolve_canvas(entry, edit.canvas, clients)
            shapes = canvas.Shapes
            if isinstance(edit, pm.AddTextboxEdit):
                g = edit.geometry
                shape = shapes.AddTextbox(1, g.left, g.top, g.width, g.height)
                shape.TextFrame.TextRange.Text = edit.text
                if edit.text_format:
                    self._set_text_format(shape.TextFrame.TextRange, edit.text_format)
                if edit.paragraph_format:
                    self._set_paragraph_format(shape.TextFrame.TextRange, edit.paragraph_format)
                if edit.text_frame:
                    self._set_text_frame(shape.TextFrame, edit.text_frame)
            elif isinstance(edit, pm.AddShapeEdit):
                g = edit.geometry
                shape = shapes.AddShape(SHAPE_TYPES[edit.shape_type], g.left, g.top, g.width, g.height)
                if edit.text is not None:
                    shape.TextFrame.TextRange.Text = edit.text
                if edit.fill:
                    self._set_fill(shape.Fill, edit.fill)
                if edit.line:
                    self._set_line(shape.Line, edit.line)
                if edit.text_format:
                    self._set_text_format(shape.TextFrame.TextRange, edit.text_format)
            elif isinstance(edit, pm.AddConnectorEdit):
                shape = shapes.AddConnector(
                    CONNECTOR_TYPES[edit.connector_type], edit.begin_x, edit.begin_y, edit.end_x, edit.end_y
                )
                if edit.begin_shape:
                    shape.ConnectorFormat.BeginConnect(self._resolve_shape(entry, edit.begin_shape, clients), edit.begin_site)
                if edit.end_shape:
                    shape.ConnectorFormat.EndConnect(self._resolve_shape(entry, edit.end_shape, clients), edit.end_site)
                if edit.line:
                    self._set_line(shape.Line, edit.line)
            elif isinstance(edit, pm.AddImageEdit):
                g = edit.geometry
                if edit.fit == "cover":
                    shape = shapes.AddShape(SHAPE_TYPES["rectangle"], g.left, g.top, g.width, g.height)
                    shape.Fill.UserPicture(edit.path)
                    shape.Line.Visible = MSO_FALSE
                else:
                    shape = shapes.AddPicture(edit.path, MSO_FALSE, MSO_TRUE, g.left, g.top, -1, -1)
                    if edit.fit == "stretch":
                        shape.LockAspectRatio = MSO_FALSE
                        shape.Width, shape.Height = g.width, g.height
                    else:
                        shape.LockAspectRatio = MSO_TRUE
                        ratio = min(g.width / float(shape.Width), g.height / float(shape.Height))
                        shape.Width, shape.Height = float(shape.Width) * ratio, float(shape.Height) * ratio
                        shape.Left = g.left + (g.width - float(shape.Width)) / 2
                        shape.Top = g.top + (g.height - float(shape.Height)) / 2
            elif isinstance(edit, pm.AddTableEdit):
                g = edit.geometry
                shape = shapes.AddTable(edit.rows, edit.columns, g.left, g.top, g.width, g.height)
                for row_index, row in enumerate(edit.data or [], start=1):
                    for column_index, text_value in enumerate(row, start=1):
                        shape.Table.Cell(row_index, column_index).Shape.TextFrame.TextRange.Text = text_value
            else:
                g = edit.geometry
                try:
                    shape = shapes.AddChart2(-1, CHART_TYPES[edit.chart_type], g.left, g.top, g.width, g.height, True)
                except Exception:
                    shape = shapes.AddChart(CHART_TYPES[edit.chart_type], g.left, g.top, g.width, g.height)
                self._set_chart_data(shape.Chart, edit.data)
                self._format_chart(
                    shape.Chart, title=edit.title, legend_position=edit.legend_position,
                    show_data_labels=edit.show_data_labels,
                )
            self._set_shape_metadata(
                shape, name=getattr(edit, "name", None), alt_text=getattr(edit, "alt_text", None)
            )
            clients[edit.client_id] = ("shape", shape)
            return

        shape = self._resolve_shape(entry, edit.shape, clients) if hasattr(edit, "shape") else None
        if isinstance(edit, pm.DeleteShapeEdit):
            shape.Delete()
        elif isinstance(edit, pm.DuplicateShapeEdit):
            duplicate = shape.Duplicate()(1)
            duplicate.Left = float(duplicate.Left) + edit.offset_x
            duplicate.Top = float(duplicate.Top) + edit.offset_y
            clients[edit.client_id] = ("shape", duplicate)
        elif isinstance(edit, pm.MoveResizeShapeEdit):
            for field, com_name in (("left", "Left"), ("top", "Top"), ("width", "Width"),
                                    ("height", "Height"), ("rotation", "Rotation")):
                value = getattr(edit, field)
                if value is not None:
                    setattr(shape, com_name, value)
        elif isinstance(edit, pm.SetShapeNameEdit):
            shape.Name = edit.name
        elif isinstance(edit, pm.SetAltTextEdit):
            shape.AlternativeText = edit.text
        elif isinstance(edit, pm.SetShapeFillEdit):
            self._set_fill(shape.Fill, edit.fill)
        elif isinstance(edit, pm.SetShapeLineEdit):
            self._set_line(shape.Line, edit.line)
        elif isinstance(edit, pm.SetShapeTextEdit):
            shape.TextFrame.TextRange.Text = edit.text
        elif isinstance(edit, pm.FormatShapeTextEdit):
            text_range = shape.TextFrame.TextRange
            if edit.span is not None:
                text_range = text_range.Characters(edit.span.start + 1, edit.span.length)
            self._set_text_format(text_range, edit.format)
        elif isinstance(edit, pm.FormatShapeParagraphEdit):
            text_range = shape.TextFrame.TextRange
            if edit.paragraph_index is not None:
                text_range = text_range.Paragraphs(edit.paragraph_index, 1)
            self._set_paragraph_format(text_range, edit.format)
        elif isinstance(edit, pm.SetTextFrameEdit):
            self._set_text_frame(shape.TextFrame, edit.format)
        elif isinstance(edit, pm.SetZOrderEdit):
            shape.ZOrder(Z_ORDER_COMMANDS[edit.command])
        elif isinstance(edit, pm.GroupShapesEdit):
            resolved = [self._resolve_shape(entry, item, clients) for item in edit.shapes]
            parent = resolved[0].Parent
            if any(self._canvas_key(item.Parent) != self._canvas_key(parent) for item in resolved):
                raise ValidationError("all grouped shapes must belong to the same canvas")
            names = [str(item.Name) for item in resolved]
            shape = parent.Shapes.Range(names).Group()
            if edit.name is not None:
                shape.Name = edit.name
            clients[edit.client_id] = ("shape", shape)
        elif isinstance(edit, pm.UngroupShapeEdit):
            shape.Ungroup()
        elif isinstance(edit, pm.SetTableCellEdit):
            cell = shape.Table.Cell(edit.row, edit.column).Shape
            cell.TextFrame.TextRange.Text = edit.text
            if edit.fill:
                self._set_fill(cell.Fill, edit.fill)
            if edit.text_format:
                self._set_text_format(cell.TextFrame.TextRange, edit.text_format)
        elif isinstance(edit, pm.MergeTableCellsEdit):
            shape.Table.Cell(edit.start_row, edit.start_column).Merge(
                shape.Table.Cell(edit.end_row, edit.end_column)
            )
        elif isinstance(edit, pm.SplitTableCellEdit):
            shape.Table.Cell(edit.row, edit.column).Split(edit.rows, edit.columns)
        elif isinstance(edit, pm.FormatTableEdit):
            table = shape.Table
            for row in range(1, int(table.Rows.Count) + 1):
                for column in range(1, int(table.Columns.Count) + 1):
                    cell_shape = table.Cell(row, column).Shape
                    if edit.fill:
                        self._set_fill(cell_shape.Fill, edit.fill)
                    if edit.text_format:
                        self._set_text_format(cell_shape.TextFrame.TextRange, edit.text_format)
            if edit.first_row_header is not None:
                table.FirstRow = MSO_TRUE if edit.first_row_header else MSO_FALSE
            if edit.banded_rows is not None:
                table.HorizBanding = MSO_TRUE if edit.banded_rows else MSO_FALSE
        elif isinstance(edit, pm.SetChartDataEdit):
            self._set_chart_data(shape.Chart, edit.data)
        elif isinstance(edit, pm.FormatChartEdit):
            self._format_chart(
                shape.Chart, chart_type=edit.chart_type, title=edit.title,
                legend_position=edit.legend_position, show_data_labels=edit.show_data_labels,
                category_axis_title=edit.category_axis_title, value_axis_title=edit.value_axis_title,
            )
        elif isinstance(edit, pm.SetHyperlinkEdit):
            action = shape.ActionSettings(PP_MOUSE_CLICK)
            action.Action = PP_ACTION_HYPERLINK
            action.Hyperlink.Address = edit.address
            if edit.tooltip is not None:
                action.Hyperlink.ScreenTip = edit.tooltip
        elif isinstance(edit, pm.AddAnimationEdit):
            slide = self._resolve_slide(entry, edit.slide, clients)
            effect = slide.TimeLine.MainSequence.AddEffect(
                shape, ANIMATION_EFFECTS[edit.effect], 0, ANIMATION_TRIGGERS[edit.trigger]
            )
            effect.Timing.Duration = edit.duration
            effect.Timing.TriggerDelayTime = edit.delay
            clients[edit.client_id] = ("animation", effect)
        elif isinstance(edit, (pm.UpdateAnimationEdit, pm.DeleteAnimationEdit, pm.ReorderAnimationEdit)):
            slide = self._resolve_slide(entry, edit.slide, clients)
            sequence = slide.TimeLine.MainSequence
            if edit.animation_index > int(sequence.Count):
                raise PresentationNotFoundError(f"animation {edit.animation_index} was not found")
            effect = sequence(edit.animation_index)
            if isinstance(edit, pm.UpdateAnimationEdit):
                if edit.trigger is not None:
                    effect.Timing.TriggerType = ANIMATION_TRIGGERS[edit.trigger]
                if edit.duration is not None:
                    effect.Timing.Duration = edit.duration
                if edit.delay is not None:
                    effect.Timing.TriggerDelayTime = edit.delay
            elif isinstance(edit, pm.DeleteAnimationEdit):
                effect.Delete()
            else:
                effect.MoveTo(edit.new_index)
        else:
            raise ValidationError(f"unsupported edit operation {edit.type!r}")

    def apply_edits(
        self,
        *,
        presentation_id: str,
        snapshot_token: str,
        edits: list[pm.PowerPointEditOperation],
        dry_run: bool,
        confirm_destructive: bool,
    ) -> pm.PowerPointApplyEditsResult:
        entry = self._entry(presentation_id)
        current_snapshot = self._snapshot_token(entry)
        if snapshot_token != current_snapshot:
            raise StaleSnapshotError(
                "presentation changed after the snapshot was read; read it again before applying edits"
            )
        changes, destructive = self._preflight_edits(entry, edits)
        if destructive and not confirm_destructive:
            raise ConfirmationRequiredError(
                "this edit batch contains destructive or content-replacing operations; "
                "set confirm_destructive=true to apply it"
            )
        if dry_run:
            return pm.PowerPointApplyEditsResult(
                presentation=self._presentation_ref(entry),
                dry_run=True,
                changes=changes,
            )

        app = self._get_app(create=False)
        clients: dict[str, tuple[str, Any]] = {}
        applied = 0
        undo_started = False
        try:
            try:
                app.StartNewUndoEntry()
                undo_started = True
            except Exception:
                LOGGER.debug("PowerPoint did not expose StartNewUndoEntry", exc_info=True)
            for edit in edits:
                self._apply_edit(entry, edit, clients)
                applied += 1
            if undo_started:
                try:
                    app.StartNewUndoEntry()
                except Exception:
                    LOGGER.debug("Could not close the PowerPoint undo entry", exc_info=True)
        except Exception as exc:
            rolled_back = False
            if undo_started:
                try:
                    app.CommandBars.ExecuteMso("Undo")
                    rolled_back = self._snapshot_token(entry) == current_snapshot
                except Exception:
                    LOGGER.exception("PowerPoint batch rollback failed")
            if not rolled_back:
                raise PartialApplyError(
                    "PowerPoint could not fully roll back a failed edit batch",
                    detail=f"{applied} of {len(edits)} operations completed before: {self._com_message(exc)}",
                ) from exc
            if isinstance(exc, OfficeMCPError):
                raise
            raise self._translate_com_error(exc, f"apply edit {applied + 1}") from exc

        entry.server_revision += 1
        created: list[pm.CreatedObjectRef] = []
        for client_id, value in clients.items():
            try:
                created.append(self._created_ref(entry, client_id, value))
            except Exception:
                LOGGER.warning("Could not materialize created object reference %s", client_id, exc_info=True)
        return pm.PowerPointApplyEditsResult(
            presentation=self._presentation_ref(entry),
            dry_run=False,
            batch_id=uuid.uuid4().hex,
            changes=changes,
            created=created,
        )

    @staticmethod
    def _confirm_overwrite(path: Path, confirm_overwrite: bool) -> None:
        if path.exists() and not confirm_overwrite:
            raise ConfirmationRequiredError(
                f"output already exists: {path}; set confirm_overwrite=true to replace it"
            )

    def save_presentation(
        self,
        *,
        presentation_id: str,
        path: str | None,
        embed_fonts: bool,
        confirm_overwrite: bool,
    ) -> pm.PresentationSaveResult:
        entry = self._entry(presentation_id)
        self._require_writeable(entry)
        presentation = entry.presentation
        try:
            if path is None:
                existing_path = self._presentation_path(presentation)
                if existing_path is None:
                    raise ValidationError("an unsaved presentation requires an explicit output path")
                presentation.Save()
                output = Path(existing_path)
                format_name = output.suffix.lower().lstrip(".")
            else:
                output = resolve_local_path(
                    path,
                    allowed_extensions=POWERPOINT_SAVE_EXTENSIONS,
                    must_exist=False,
                    label="presentation output",
                )
                self._confirm_overwrite(output, confirm_overwrite)
                file_format, format_name = SAVE_FORMATS[output.suffix.lower()]
                presentation.SaveAs(str(output), file_format, MSO_TRUE if embed_fonts else MSO_FALSE)
            entry.server_revision += 1
            return pm.PresentationSaveResult(
                presentation=self._presentation_ref(entry),
                path=str(output),
                format=format_name,
            )
        except OfficeMCPError:
            raise
        except Exception as exc:
            raise self._translate_com_error(exc, "save the presentation") from exc

    def export_pdf(
        self,
        *,
        presentation_id: str,
        output_path: str,
        output_type: str,
        include_hidden: bool,
        start_slide: int | None,
        end_slide: int | None,
        confirm_overwrite: bool,
    ) -> pm.PresentationExportResult:
        if output_type not in OUTPUT_TYPES:
            raise ValidationError(f"unsupported PDF output type {output_type!r}")
        if (start_slide is None) != (end_slide is None):
            raise ValidationError("start_slide and end_slide must be provided together")
        entry = self._entry(presentation_id)
        presentation = entry.presentation
        output = resolve_local_path(
            output_path,
            allowed_extensions=PDF_EXTENSIONS,
            must_exist=False,
            label="PDF output",
        )
        self._confirm_overwrite(output, confirm_overwrite)
        slide_count = int(presentation.Slides.Count)
        if start_slide is not None:
            if not (1 <= start_slide <= end_slide <= slide_count):
                raise ValidationError("PDF slide range is outside the presentation")
        if slide_count == 0:
            raise ValidationError("cannot export a presentation with no slides")
        try:
            presentation.PrintOptions.Ranges.ClearAll()
            range_start = start_slide or 1
            range_end = end_slide or slide_count
            print_range = presentation.PrintOptions.Ranges.Add(range_start, range_end)
            kwargs: dict[str, Any] = {
                "Path": str(output),
                "FixedFormatType": PP_FIXED_FORMAT_PDF,
                "OutputType": OUTPUT_TYPES[output_type],
                "PrintHiddenSlides": include_hidden,
                "IncludeDocProperties": True,
                "KeepIRMSettings": True,
                "DocStructureTags": True,
                "BitmapMissingFonts": True,
                "UseISO19005_1": False,
                "PrintRange": print_range,
            }
            if start_slide is not None:
                kwargs["RangeType"] = PP_PRINT_SLIDE_RANGE
            else:
                kwargs["RangeType"] = PP_PRINT_ALL
            presentation.ExportAsFixedFormat(**kwargs)
            return pm.PresentationExportResult(
                presentation=self._presentation_ref(entry), output_path=str(output)
            )
        except OfficeMCPError:
            raise
        except Exception as exc:
            raise self._translate_com_error(exc, "export the presentation as PDF") from exc

    def render_slides(
        self,
        *,
        presentation_id: str,
        output_dir: str,
        slide_ids: list[int] | None,
        image_format: str,
        width_px: int,
        height_px: int | None,
        confirm_overwrite: bool,
    ) -> pm.RenderSlidesResult:
        if image_format not in {"png", "jpg"}:
            raise ValidationError("image_format must be png or jpg")
        if not 16 <= width_px <= 10000 or (height_px is not None and not 16 <= height_px <= 10000):
            raise ValidationError("render dimensions must be between 16 and 10000 pixels")
        entry = self._entry(presentation_id)
        presentation = entry.presentation
        directory = resolve_local_directory(output_dir, must_exist=True, label="render output directory")
        slides = (
            [self._find_slide(presentation, slide_id) for slide_id in slide_ids]
            if slide_ids else [presentation.Slides(index) for index in range(1, int(presentation.Slides.Count) + 1)]
        )
        computed_height = height_px or max(
            16,
            round(
                width_px
                * float(presentation.PageSetup.SlideHeight)
                / float(presentation.PageSetup.SlideWidth)
            ),
        )
        outputs = [
            directory / f"slide-{int(slide.SlideIndex):03d}-{int(slide.SlideID)}.{image_format}"
            for slide in slides
        ]
        existing = [path for path in outputs if path.exists()]
        if existing and not confirm_overwrite:
            raise ConfirmationRequiredError(
                f"{len(existing)} rendered slide file(s) already exist; "
                "set confirm_overwrite=true to replace them"
            )
        try:
            rendered: list[pm.RenderedSlide] = []
            for slide, path_value in zip(slides, outputs, strict=True):
                slide.Export(str(path_value), image_format.upper(), width_px, computed_height)
                rendered.append(
                    pm.RenderedSlide(
                        slide_id=int(slide.SlideID),
                        slide_index=int(slide.SlideIndex),
                        output_path=str(path_value),
                    )
                )
            return pm.RenderSlidesResult(
                presentation=self._presentation_ref(entry), format=image_format, slides=rendered
            )
        except Exception as exc:
            raise self._translate_com_error(exc, "render presentation slides") from exc

    def close_presentation(
        self,
        *,
        presentation_id: str,
        disposition: str,
        confirm_destructive: bool,
    ) -> pm.PresentationCloseResult:
        if disposition not in {"require_clean", "save", "discard"}:
            raise ValidationError("disposition must be require_clean, save, or discard")
        entry = self._entry(presentation_id)
        presentation = entry.presentation
        is_saved = bool(presentation.Saved)
        if disposition == "require_clean" and not is_saved:
            raise ConfirmationRequiredError(
                "presentation has unsaved changes; choose save or discard explicitly"
            )
        if disposition == "discard" and not is_saved and not confirm_destructive:
            raise ConfirmationRequiredError(
                "discarding unsaved changes requires confirm_destructive=true"
            )
        try:
            if disposition == "save" and not is_saved:
                if self._presentation_path(presentation) is None:
                    raise ValidationError("save the untitled presentation to a path before closing it")
                presentation.Save()
            elif disposition == "discard":
                presentation.Saved = MSO_TRUE
            presentation.Close()
        except OfficeMCPError:
            raise
        except Exception as exc:
            raise self._translate_com_error(exc, "close the presentation") from exc

        self._presentations.pop(entry.presentation_id, None)
        app_quit = False
        if self._app_owned and not self._presentations:
            try:
                self._app.Quit()
                app_quit = True
                self._app = None
                self._app_owned = False
            except Exception:
                LOGGER.warning("Could not quit owned PowerPoint application", exc_info=True)
        return pm.PresentationCloseResult(
            presentation_id=entry.presentation_id, closed=True, application_quit=app_quit
        )

    def shutdown(self) -> None:
        if self._excel_app is not None and self._excel_owned:
            try:
                self._excel_app.Quit()
            except Exception:
                LOGGER.warning("Could not shut down Excel cleanly", exc_info=True)
            finally:
                self._excel_app = None
                self._excel_owned = False
        if self._app is None or not self._app_owned:
            return
        try:
            self._register_open_presentations()
            if any(not bool(entry.presentation.Saved) for entry in self._presentations.values()):
                LOGGER.warning("Leaving PowerPoint open because a presentation has unsaved changes")
                return
            self._app.Quit()
        except Exception:
            LOGGER.warning("Could not shut down PowerPoint cleanly", exc_info=True)
        finally:
            self._app = None
            self._app_owned = False
