from __future__ import annotations

import pytest

from office_mcp.cli import _print_doctor_human
from office_mcp.errors import WordUnavailableError
from office_mcp.word_backend import (
    MICROSOFT_WORD_PROVIDER,
    WPS_PROVIDER,
    WordBackend,
    _choose_provider,
    _ProviderRegistration,
    _server_executable,
)


def _registration(provider, *, registered: bool = True) -> _ProviderRegistration:
    return _ProviderRegistration(
        provider=provider,
        registered=registered,
        version="12.1.0.28043" if provider is WPS_PROVIDER else "16.0.0.0",
        product=provider.product_name,
        office_platform="x86" if provider is WPS_PROVIDER else "x64",
    )


def test_wps_is_selected_before_microsoft_word() -> None:
    selected = _choose_provider(
        [_registration(WPS_PROVIDER), _registration(MICROSOFT_WORD_PROVIDER)]
    )
    assert selected is WPS_PROVIDER


def test_microsoft_word_is_used_only_when_wps_is_not_registered() -> None:
    selected = _choose_provider(
        [
            _registration(WPS_PROVIDER, registered=False),
            _registration(MICROSOFT_WORD_PROVIDER),
        ]
    )
    assert selected is MICROSOFT_WORD_PROVIDER


@pytest.mark.parametrize(
    ("command", "expected"),
    [
        ('"E:\\WPS Office\\office6\\wps.exe" /Automation', "E:\\WPS Office\\office6\\wps.exe"),
        ("C:\\Program Files\\Microsoft Office\\WINWORD.EXE /Automation", "C:\\Program Files\\Microsoft Office\\WINWORD.EXE"),
    ],
)
def test_server_executable_accepts_quoted_and_unquoted_paths(
    command: str, expected: str
) -> None:
    assert _server_executable(command) == expected


def test_wps_start_failure_does_not_fall_back_to_word() -> None:
    calls: list[tuple[str, str]] = []

    class FailingComClient:
        def GetActiveObject(self, progid: str):
            calls.append(("get", progid))
            raise RuntimeError("not running")

        def DispatchEx(self, progid: str):
            calls.append(("dispatch", progid))
            raise RuntimeError("start failed")

    backend = WordBackend()
    backend.win32com = FailingComClient()
    backend._provider_registrations = lambda: [
        _registration(WPS_PROVIDER),
        _registration(MICROSOFT_WORD_PROVIDER),
    ]

    with pytest.raises(WordUnavailableError, match="WPS Writer could not be started"):
        backend._get_app(create=True)

    assert calls == [
        ("get", "KWPS.Application"),
        ("dispatch", "KWPS.Application"),
    ]


def test_status_reports_selected_and_available_providers() -> None:
    class RunningApp:
        Version = "12.1.0.28043"

        @property
        def ActiveDocument(self):
            raise RuntimeError("no active document")

    class ComClient:
        def GetActiveObject(self, progid: str):
            assert progid == "KWPS.Application"
            return RunningApp()

    backend = WordBackend()
    backend.win32com = ComClient()
    backend._provider_registrations = lambda: [
        _registration(WPS_PROVIDER),
        _registration(MICROSOFT_WORD_PROVIDER),
    ]

    status = backend.status()

    assert status.word_registered is True
    assert status.word_running is True
    assert status.word_provider == "wps"
    assert status.available_word_providers == ["wps", "microsoft_word"]
    assert status.office_product == "WPS Office"
    assert status.message == "WPS Writer is ready"


def test_doctor_prints_word_provider_details(capsys: pytest.CaptureFixture[str]) -> None:
    _print_doctor_human(
        "word",
        {
            "supported_platform": True,
            "word_registered": True,
            "word_running": False,
            "word_provider": "wps",
            "available_word_providers": ["wps", "microsoft_word"],
            "word_version": "12.1.0.28043",
            "office_product": "WPS Office",
            "office_platform": "x86",
        },
    )

    output = capsys.readouterr().out
    assert "Selected provider : wps" in output
    assert "Available providers: wps, microsoft_word" in output
