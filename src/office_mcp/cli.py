"""Command-line entry point for Office MCP."""

from __future__ import annotations

import argparse
import json
import logging
import sys

from . import __version__
from .errors import OfficeMCPError


def _parser() -> argparse.ArgumentParser:
    parser = argparse.ArgumentParser(
        prog="office-mcp",
        description="Local WPS Writer, Microsoft Word, and PowerPoint MCP server for Windows.",
    )
    parser.add_argument("--version", action="version", version=f"%(prog)s {__version__}")
    parser.add_argument(
        "--log-level",
        choices=("DEBUG", "INFO", "WARNING", "ERROR"),
        default="WARNING",
        help="Logs are written to stderr so stdio MCP framing remains clean.",
    )
    subparsers = parser.add_subparsers(dest="command")
    subparsers.add_parser("serve", help="Run the MCP server over stdio (default).")
    doctor = subparsers.add_parser("doctor", help="Check Python, pywin32, and Office COM readiness.")
    doctor.add_argument("--json", action="store_true", help="Print machine-readable JSON.")
    doctor.add_argument(
        "--app",
        choices=("word", "powerpoint", "all"),
        default="word",
        help="Office application to diagnose (default: word).",
    )
    return parser


def _doctor_one(app_name: str) -> tuple[bool, dict[str, object]]:
    if app_name == "word":
        from .word_service import WordService

        service = WordService()
        registered_field = "word_registered"
    else:
        from .powerpoint_service import PowerPointService

        service = PowerPointService()
        registered_field = "powerpoint_registered"
    try:
        status = service.call_sync("status")
    except (OfficeMCPError, ImportError) as exc:
        return False, {"ok": False, "error": str(exc)}
    finally:
        service.close()
    payload = {
        "ok": bool(status.supported_platform and getattr(status, registered_field)),
        **status.model_dump(),
    }
    return bool(payload["ok"]), payload


def _print_doctor_human(app_name: str, payload: dict[str, object]) -> None:
    label = "Word / WPS Writer" if app_name == "word" else "PowerPoint"
    print(f"  {label}")
    if "error" in payload:
        print(f"    Error             : {payload['error']}")
        return
    print(f"    Platform supported: {payload['supported_platform']}")
    print(f"    COM registered    : {payload[f'{app_name}_registered']}")
    print(f"    Running           : {payload[f'{app_name}_running']}")
    if app_name == "word":
        providers = payload.get("available_word_providers") or []
        print(f"    Selected provider : {payload.get('word_provider') or 'none'}")
        print(f"    Available providers: {', '.join(providers) if providers else 'none'}")
    print(f"    Version           : {payload.get(f'{app_name}_version') or 'unknown'}")
    print(f"    Office product    : {payload.get('office_product') or 'unknown'}")
    print(f"    Office architecture: {payload.get('office_platform') or 'unknown'}")
    if app_name == "powerpoint":
        print(f"    Excel registered  : {payload.get('excel_registered', False)}")


def _doctor(as_json: bool, app_name: str = "word") -> int:
    names = ("word", "powerpoint") if app_name == "all" else (app_name,)
    results = {name: _doctor_one(name) for name in names}
    overall = all(ok for ok, _ in results.values())
    if as_json:
        payload: dict[str, object]
        if app_name == "all":
            payload = {"ok": overall, **{name: value for name, (_, value) in results.items()}}
        else:
            payload = results[app_name][1]
        print(json.dumps(payload, ensure_ascii=False, indent=2))
    else:
        print("Office MCP doctor")
        for name, (_, payload) in results.items():
            _print_doctor_human(name, payload)
    return 0 if overall else 1


def main(argv: list[str] | None = None) -> None:
    parser = _parser()
    args = parser.parse_args(argv)
    logging.basicConfig(
        level=getattr(logging, args.log_level),
        stream=sys.stderr,
        format="%(asctime)s %(levelname)s %(name)s: %(message)s",
    )
    command = args.command or "serve"
    if command == "doctor":
        code = _doctor(bool(args.json), args.app)
        if code:
            raise SystemExit(code)
        return
    from .server import run_stdio

    run_stdio()


if __name__ == "__main__":
    main()
