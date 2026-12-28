"""
Command line: ``msaccess-ui-pilot <mcp|serve|run>``.

- ``mcp``    MCP server over stdio.
- ``serve``  JSON lines over stdin/stdout for scripts (e.g. PowerShell):
             one request per line ``{"id": 1, "cmd": "click", "args": {...}}``,
             one response per line ``{"id": 1, "ok": true, "result": {...}}`` or
             ``{"id": 1, "ok": false, "error": "..."}``.  ``{"cmd": "quit"}`` or the
             end of stdin stops the session and ends the process.
- ``run``    a JSON file with a list of ``{"cmd": ..., "args": {...}}`` in one
             process; prints one response line per step, then stops the session.

Commands: session, open, prepare, click, keys, combo, state, dialog, menu
(see ``actions.COMMANDS``; the arguments are those of the MCP tools).  The session
lives as long as the process: Access belongs to it.

Logging goes to stderr; stdout carries only the protocol.
"""

import argparse
import json
import logging
import sys
from pathlib import Path
from typing import Any, Iterable, TextIO

from . import __version__


def _response(request_id: Any, ok: bool, payload: Any) -> dict:
    response = {"id": request_id, "ok": ok}
    response["result" if ok else "error"] = payload
    return response


def handle(request: Any) -> dict:
    """One request -> one response.  Never raises."""
    from . import actions

    request_id = request.get("id") if isinstance(request, dict) else None
    if not isinstance(request, dict) or not isinstance(request.get("cmd"), str):
        return _response(request_id, False, "a request is an object with 'cmd' (string) and optional 'args'")
    cmd, args = request["cmd"], request.get("args") or {}
    if cmd not in actions.COMMANDS:
        return _response(request_id, False,
                         f"unknown cmd {cmd!r} (known: {', '.join(actions.COMMANDS)}, quit)")
    if not isinstance(args, dict):
        return _response(request_id, False, "'args' must be an object")
    try:
        result = actions.COMMANDS[cmd](**args)
    except Exception as exc:  # noqa: BLE001 - reported to the caller
        return _response(request_id, False, f"{type(exc).__name__}: {exc}")
    if isinstance(result, dict) and "error" in result:
        # the command ran but reports a problem (e.g. a dialog is open): keep the full result
        return {"id": request_id, "ok": False, "error": result["error"], "result": result}
    return _response(request_id, True, result)


def _write(out: TextIO, response: dict) -> None:
    out.write(json.dumps(response, ensure_ascii=False, default=str) + "\n")
    out.flush()


def _run_requests(requests: Iterable[Any], out: TextIO) -> None:
    from . import actions

    try:
        for request in requests:
            if isinstance(request, dict) and request.get("cmd") == "quit":
                _write(out, _response(request.get("id"), True, {"quit": True}))
                break
            _write(out, handle(request))
    finally:
        actions.shutdown_session()


def _parse_lines(lines: Iterable[str], out: TextIO):
    for line in lines:
        line = line.strip()
        if not line:
            continue
        try:
            yield json.loads(line)
        except json.JSONDecodeError as exc:
            _write(out, _response(None, False, f"invalid JSON: {exc}"))


def serve(stdin: TextIO, stdout: TextIO) -> None:
    import pythoncom

    pythoncom.CoInitialize()
    try:
        _run_requests(_parse_lines(stdin, stdout), stdout)
    finally:
        pythoncom.CoUninitialize()


def run_file(path: Path, stdout: TextIO) -> int:
    steps = json.loads(path.read_text(encoding="utf-8-sig"))
    if not isinstance(steps, list):
        raise SystemExit(f"{path}: expected a JSON list of steps")
    import pythoncom

    pythoncom.CoInitialize()
    try:
        _run_requests(steps, stdout)
    finally:
        pythoncom.CoUninitialize()
    return 0


def main(argv: list[str] | None = None) -> int:
    parser = argparse.ArgumentParser(prog="msaccess-ui-pilot",
                                     description="Operate Microsoft Access forms and dialogs like a user.")
    parser.add_argument("--version", action="version", version=f"%(prog)s {__version__}")
    parser.add_argument("--log-level", default="WARNING", help="log level on stderr (default WARNING)")
    sub = parser.add_subparsers(dest="command", required=True)
    sub.add_parser("mcp", help="MCP server over stdio")
    sub.add_parser("serve", help="JSON lines over stdin/stdout")
    run_parser = sub.add_parser("run", help="run a JSON file with a list of steps")
    run_parser.add_argument("steps", type=Path)
    args = parser.parse_args(argv)

    logging.basicConfig(stream=sys.stderr, level=args.log_level.upper(),
                        format="%(asctime)s [%(levelname)s] %(name)s: %(message)s")
    if args.command == "mcp":
        from .mcp_server import run

        run()
        return 0
    # The protocol is UTF-8, whatever the console code page is.
    sys.stdin.reconfigure(encoding="utf-8")
    sys.stdout.reconfigure(encoding="utf-8", newline="\n")
    if args.command == "serve":
        serve(sys.stdin, sys.stdout)
        return 0
    return run_file(args.steps, sys.stdout)


if __name__ == "__main__":
    sys.exit(main())
