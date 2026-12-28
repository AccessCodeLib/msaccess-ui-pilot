"""
MCP server: the commands of ``actions`` as tools ``msaccess_ui_pilot_<command>``.

A thin layer: every tool call runs ``actions.COMMANDS[<command>](**arguments)``
on one dedicated COM thread (the session and its Access proxy belong to that
thread).  The result is returned as JSON text.
"""

import asyncio
import concurrent.futures
import json
import logging
import traceback

import mcp.types as types
from mcp.server import Server
from mcp.server.stdio import stdio_server

from . import actions

log = logging.getLogger("msaccess_ui_pilot")

PREFIX = "msaccess_ui_pilot_"


def _init_com() -> None:
    import pythoncom

    pythoncom.CoInitialize()


def _shutdown_com() -> None:
    import pythoncom

    try:
        actions.shutdown_session()
    finally:
        pythoncom.CoUninitialize()


TOOLS = [
    types.Tool(
        name=PREFIX + "session",
        description=(
            "Start, stop or inspect the UI session. Two ways to start: "
            "(1) open_path: start an OWN Access instance and open this database (shared, no settings changed; "
            "a warning if another Access already has it open). "
            "(2) attach_pid and/or attach_path: the RUNNING Access instance that already has the database open "
            "for this test (e.g. opened by another tool); its window is not changed, and "
            "stop only lets go of it. If two instances have the path open, pass attach_pid as well. "
            "Input to forms is sent as window messages; by default Access must not take the foreground, so the "
            "user's PC stays usable. window_state 'front' (own instance) or allow_foreground=true allows it, "
            "e.g. for screen recordings. Screen recordings: set the base pace once (typing_cps, cursor_seconds, "
            "action_pause; default is full speed) and then only speed (factor, 0.5 = half as fast); "
            "show_cursor=true moves "
            "the REAL mouse cursor to each click target (needs the foreground; the user must not use the PC "
            "meanwhile; while Access is not in front, clicks send nothing and return an error). Pass them on start or change them later with action='configure'. action='front' brings "
            "the Access window of the session (own or attached) to the foreground and allows the foreground. "
            "Stop the session when done."
        ),
        inputSchema={
            "type": "object",
            "properties": {
                "action": {"type": "string", "enum": ["start", "stop", "status", "configure", "front"]},
                "open_path": {"type": "string",
                              "description": "Own instance: database (.accdb/.mdb) to open"},
                "attach_pid": {"type": "integer", "description": "Attach: PID of the running Access instance"},
                "attach_path": {"type": "string",
                                "description": "Attach: database the running Access instance has open"},
                "window_state": {
                    "type": "string", "enum": ["hidden", "behind", "front"], "default": "hidden",
                    "description": "Own instance only: hidden (default), shown behind other windows without "
                                   "activation, or front (shown and brought to the foreground)",
                },
                "allow_foreground": {"type": "boolean",
                                     "description": "Allow Access in the foreground (default: only with front)"},
                "typing_cps": {"type": "number", "exclusiveMinimum": 0, "maximum": 1000,
                               "description": "Base pace: typed characters (or keys) per second (default 100)"},
                "cursor_seconds": {"type": "number", "minimum": 0, "maximum": 10,
                                   "description": "Base pace, show_cursor: seconds for a cursor move over half "
                                                  "the screen width; shorter moves a little faster, longer a "
                                                  "little slower, like a hand (default 0.6)"},
                "action_pause": {"type": "number", "minimum": 0, "maximum": 10,
                                 "description": "Base pace: seconds to wait after each click, key step, combo, "
                                                "dialog answer (default 0)"},
                "speed": {"type": "number", "minimum": 0.05, "maximum": 20,
                          "description": "Factor on the base pace: 1 = as set, 0.5 = half as fast, 2 = twice as "
                                         "fast (default 1)"},
                "show_cursor": {"type": "boolean",
                                "description": "Move the real mouse cursor to click targets (default false)"},
                "restart": {"type": "boolean", "default": False,
                            "description": "Stop a running session first"},
            },
            "required": ["action"],
        },
    ),
    types.Tool(
        name=PREFIX + "open",
        description="Open or close a form in the UI session (fires the form's events).",
        inputSchema={
            "type": "object",
            "properties": {
                "form": {"type": "string", "description": "Form name"},
                "action": {"type": "string", "enum": ["open", "close"], "default": "open"},
                "view": {"type": "string", "enum": ["form", "datasheet"], "default": "form"},
                "where": {"type": "string", "description": "WhereCondition for OpenForm"},
                "open_args": {"type": "string", "description": "OpenArgs for OpenForm"},
                "inside_width": {"type": "integer",
                                 "description": "InsideWidth in twips after opening (form view only; ignored with a "
                                                "warning if the database shows forms as tabbed documents)"},
                "inside_height": {"type": "integer", "description": "InsideHeight in twips after opening (see inside_width)"},
            },
            "required": ["form"],
        },
    ),
    types.Tool(
        name=PREFIX + "prepare",
        description=(
            "Set preconditions through the object model; they may BYPASS events by design: "
            "goto a record ({\"goto\": 3 | \"first\" | \"last\" | \"new\"}), move the focus "
            "({\"focus\": \"txtName\"}), set values without events ({\"value\": {\"txtName\": \"x\"}}), "
            "scroll a record into view as first selected row ({\"sel_top\": 20}), measure datasheet cells "
            "before clicking them ({\"calibrate\": \"txtName\"}; again after scrolling), save the current "
            "record ({\"save\": true}; fires BeforeUpdate, a message box is answered with "
            f"{PREFIX}dialog). With subform, the steps act on that subform. "
            f"Use {PREFIX}click/keys/combo for the action under test."
        ),
        inputSchema={
            "type": "object",
            "properties": {
                "form": {"type": "string"},
                "steps": {"type": "array", "items": {"type": "object"},
                          "description": "Steps in order, each an object with exactly one key"},
                "subform": {"type": "string", "description": "Subform control name, e.g. 'sfrItems'"},
            },
            "required": ["form", "steps"],
        },
    ),
    types.Tool(
        name=PREFIX + "click",
        description=(
            "Click a control by name, like a user, via window messages (no cursor movement, no foreground). "
            "Subform controls as 'sfrOrders.txtQty'. Continuous forms and datasheets: row = record "
            f"position or 'new'; the row must be visible (scroll with {PREFIX}prepare sel_top/goto). "
            f"Datasheets need a calibrate step first; prefer {PREFIX}keys there (Down = next record). "
            "A control outside the visible part of the form is scrolled into view; one that a user could not "
            "click (covered by another control, other tab page) is an error and nothing is sent. Check boxes, "
            "option and toggle buttons return value before/after and a warning if the click changed nothing. "
            "A click that does not move the focus is reported in warnings (seen when leaving a datasheet "
            f"subform): then move the focus with {PREFIX}prepare focus. "
            "Afterwards the text of a text box/combo is selected (select_all) so typing replaces it in "
            "every window state. button='right' opens the context menu, if there is one: the result has 'menu' "
            "with its entries (text, enabled, checked, submenu) or {\"open\": false}; choose an entry or close it "
            f"with {PREFIX}menu, until then other tools send no input. The menu is visible on the user's screen even "
            "if Access is hidden (ShowPopup without coordinates: at the real mouse pointer); the user should not "
            "click meanwhile."
        ),
        inputSchema={
            "type": "object",
            "properties": {
                "form": {"type": "string"},
                "control": {"type": "string"},
                "button": {"type": "string", "enum": ["left", "right"], "default": "left"},
                "double": {"type": "boolean", "default": False, "description": "Left button only"},
                "select_all": {"type": "boolean", "default": True},
                "row": {"anyOf": [{"type": "integer", "minimum": 1}, {"type": "string", "enum": ["new"]}],
                        "description": "Continuous form/datasheet: record position of the row, or 'new'"},
            },
            "required": ["form", "control"],
        },
    ),
    types.Tool(
        name=PREFIX + "keys",
        description=(
            "Type into the control that has the focus, via window messages: steps like "
            "[{\"chars\": \"Ann\"}, {\"key\": \"tab\"}]. Keys: enter, tab, escape, backspace, delete, "
            "up, down, left, right, home, end, pageup, pagedown, space, f1-f12. Note: in Access form "
            "view Down moves to the next field, not the next record. After Access lost the foreground there "
            "is no focus window: the call fails, click the control first."
        ),
        inputSchema={
            "type": "object",
            "properties": {
                "steps": {"type": "array", "items": {"type": "object"}},
                "form": {"type": "string", "description": "Form whose state to return afterwards"},
            },
            "required": ["steps"],
        },
    ),
    types.Tool(
        name=PREFIX + "combo",
        description=(
            "Choose a combo box entry like a user: by row (0-based, opens the list and clicks the row; "
            "visible rows only) or by text (typed, then Enter)."
        ),
        inputSchema={
            "type": "object",
            "properties": {
                "form": {"type": "string"},
                "control": {"type": "string"},
                "row": {"type": "integer"},
                "text": {"type": "string"},
            },
            "required": ["form", "control"],
        },
    ),
    types.Tool(
        name=PREFIX + "state",
        description=(
            "Read the state of a form in the UI session: Dirty, NewRecord, CurrentRecord, active "
            "control, and control properties (default Value, Enabled, Locked, Visible). saved_record=true "
            "adds the saved field values of the current record. Works while a dialog is open."
        ),
        inputSchema={
            "type": "object",
            "properties": {
                "form": {"type": "string"},
                "controls": {"type": "array", "items": {"type": "string"},
                             "description": "Control names (default: all)"},
                "properties": {"type": "array", "items": {"type": "string"}},
                "saved_record": {"type": "boolean", "default": False},
                "subform": {"type": "string",
                            "description": "Read this subform ('sfrItems'); control names relative to it"},
            },
            "required": ["form"],
        },
    ),
    types.Tool(
        name=PREFIX + "dialog",
        description=(
            "Read or answer a message box (MsgBox, InputBox) of the UI session, without COM and "
            "without the foreground. action='read' lists open dialogs (title, text, buttons; wait = seconds "
            "to wait for one). action='answer' presses button ('yes', 'no', 'ok', 'cancel', 'abort', "
            "'retry', 'ignore', an id or the caption; captions are localized) after typing text into an "
            "InputBox. The result says whether the dialog closed, shows a following dialog and reports calls "
            "the dialog had blocked (e.g. a prepare 'save': ok, or failed when BeforeUpdate cancelled). "
            f"acDialog forms are no message boxes: use {PREFIX}click/keys on them. Built-in Access "
            "messages (required field, validation rule, duplicate key, delete confirmation) do not appear in "
            "an automation instance; the click/keys tools warn about records that were not saved instead."
        ),
        inputSchema={
            "type": "object",
            "properties": {
                "action": {"type": "string", "enum": ["read", "answer"], "default": "read"},
                "button": {"anyOf": [{"type": "string"}, {"type": "integer"}]},
                "text": {"type": "string", "description": "InputBox: text to enter before pressing button"},
                "wait": {"type": "number", "description": "read: seconds to wait for a dialog", "default": 0},
                "form": {"type": "string", "description": "Form whose state to add to the result"},
            },
        },
    ),
    types.Tool(
        name=PREFIX + "menu",
        description=(
            f"Use the context menu that {PREFIX}click with button='right' opened (ShortcutMenuBar, ShowPopup, "
            "Windows API menus). action='read' lists the entries, 'choose' runs the entry with this text, 'close' "
            "closes the menu without choosing. choose marks the entry with the Down key and presses Enter, as "
            "window messages; a missing, ambiguous or disabled entry or a submenu is an error, nothing is sent and "
            "the menu stays open. A message box opened by the entry is reported in 'dialog'."
        ),
        inputSchema={
            "type": "object",
            "properties": {
                "action": {"type": "string", "enum": ["read", "choose", "close"], "default": "read"},
                "text": {"type": "string", "description": "choose: text of the entry (case and '&' do not matter)"},
                "form": {"type": "string", "description": "Form whose state to add to the result"},
            },
        },
    ),
]


def call_tool_sync(name: str, arguments: dict) -> dict:
    """Run one tool call on the COM thread; errors become {"error": ...}."""
    if not name.startswith(PREFIX) or name[len(PREFIX):] not in actions.COMMANDS:
        return {"error": f"unknown tool {name!r}"}
    command = actions.COMMANDS[name[len(PREFIX):]]
    try:
        return command(**(arguments or {}))
    except Exception as exc:  # noqa: BLE001 - reported to the client
        log.debug("tool %s failed:\n%s", name, traceback.format_exc())
        return {"error": f"{type(exc).__name__}: {exc}"}


def create_server(executor: concurrent.futures.Executor) -> Server:
    server = Server("msaccess-ui-pilot")

    @server.list_tools()
    async def list_tools() -> list[types.Tool]:
        return TOOLS

    @server.call_tool()
    async def call_tool(name: str, arguments: dict) -> list[types.TextContent]:
        loop = asyncio.get_running_loop()
        result = await loop.run_in_executor(executor, call_tool_sync, name, arguments)
        return [types.TextContent(type="text", text=json.dumps(result, ensure_ascii=False, indent=2))]

    return server


async def main() -> None:
    executor = concurrent.futures.ThreadPoolExecutor(max_workers=1, thread_name_prefix="com",
                                                     initializer=_init_com)
    server = create_server(executor)
    try:
        async with stdio_server() as (read_stream, write_stream):
            await server.run(read_stream, write_stream, server.create_initialization_options())
    finally:
        loop = asyncio.get_running_loop()
        try:
            await loop.run_in_executor(executor, _shutdown_com)
        except Exception as exc:  # noqa: BLE001 - shutdown must go on
            log.warning("session shutdown failed: %s", exc)
        executor.shutdown(wait=True)


def run() -> None:
    asyncio.run(main())
