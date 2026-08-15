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
        description="Local Microsoft Word MCP server for Windows.",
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
    doctor = subparsers.add_parser("doctor", help="Check Python, pywin32, and Word COM readiness.")
    doctor.add_argument("--json", action="store_true", help="Print machine-readable JSON.")
    return parser


def _doctor(as_json: bool) -> int:
    from .word_service import WordService

    service = WordService()
    try:
        status = service.call_sync("status")
    except (OfficeMCPError, ImportError) as exc:
        if as_json:
            print(json.dumps({"ok": False, "error": str(exc)}, ensure_ascii=False))
        else:
            print(f"Office MCP doctor: FAILED\n{exc}")
        return 1
    finally:
        service.close()

    payload = {"ok": bool(status.supported_platform and status.word_registered), **status.model_dump()}
    if as_json:
        print(json.dumps(payload, ensure_ascii=False, indent=2))
    else:
        print("Office MCP doctor")
        print(f"  Platform supported : {status.supported_platform}")
        print(f"  Word registered    : {status.word_registered}")
        print(f"  Word running       : {status.word_running}")
        print(f"  Word version       : {status.word_version or 'unknown'}")
        print(f"  Office product     : {status.office_product or 'unknown'}")
        print(f"  Office architecture: {status.office_platform or 'unknown'}")
    return 0 if payload["ok"] else 1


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
        code = _doctor(bool(args.json))
        if code:
            raise SystemExit(code)
        return
    from .server import run_stdio

    run_stdio()


if __name__ == "__main__":
    main()

