# msaccess-ui-pilot

Operate Microsoft Access forms and dialogs like a user and read their state, in the background if wanted:
no focus stealing, no global mouse or keyboard. For UI tests, automation, screen recordings and AI agents.

One Python package with three ways in:

- **MCP server** (`msaccess-ui-pilot mcp`): tools `msaccess_ui_pilot_*` for AI agents.
- **Command line** (`msaccess-ui-pilot serve` / `run`): JSON in, JSON out, for scripts such as PowerShell.
- **Library** (`msaccess_ui_pilot.actions`): the same commands as Python functions.

Tested with Microsoft 365 Access x64 and Python 3.12.

## How it works

- **Input** (the action under test) is sent only as window messages to the Access windows
  (`PostMessage` / `SendMessageTimeout`): clicks at the position of a control, keys to the focus window.
  The position is checked with a hit test: scrolled forms and anchored controls are clicked where they really are,
  a control covered by another one is an error (a user could not click it either).
  A click fires `Click` once. Exception: after a double click in a hidden Access, text boxes fire no `Click` until
  another kind of control is clicked; `click` warns about it. Use `behind` to test double clicks.
  No `SendKeys`, `SendInput`, `keybd_event`, `mouse_event`. The cursor does not move (unless `show_cursor` is on)
  and the user can keep working.
- **Preconditions** may bypass events on purpose (`OpenForm`, `Bookmark`, `SetFocus`, `Value`).
- **Form size:** `open` sets `inside_width` / `inside_height`, but Access ignores them when the database shows forms
  as tabbed documents (the default of new databases). Then the form fills the Access window, and the result contains
  a warning with the actual size.
- **State** is read through the object model (`Value`, `Enabled`, `Dirty`, `CurrentRecord`, saved record via DAO).
- **Dialogs** (`MsgBox`, `InputBox`, `acDialog` forms) are detected without COM and answered by button id.
  Built-in Access messages (required field, validation rule, delete confirmation) do not appear in an
  own instance (`open_path`); records that were not saved are reported as warnings instead.

- **Context menus** open with `click` and `button: "right"`; `menu` reads the entries, chooses one by its text or
  closes the menu. Works for `ShortcutMenuBar`, `ShowPopup` and Windows API menus (`TrackPopupMenu`); entries of
  submenus cannot be chosen. The entry is marked with the Down key and run with Enter, as window messages to the menu.
  While a menu is open, the other commands send no input and report it.
  **A context menu is visible on the screen even if Access is hidden**, above all other windows; `ShowPopup` without
  coordinates opens it at the real mouse pointer. If the pointer marks another entry or opens a submenu meanwhile,
  `menu` corrects that before it chooses. Don't click while a menu is open: you could hit an entry.

Controls are addressed by name (`txtQty`, subform controls as `sfrItems.txtQty`); the tool computes the position
(twips, DPI, sections, continuous form rows, datasheet cells).

## Sessions: own instance or attach

| Start with | Instance | File | Window | `stop` |
|---|---|---|---|---|
| `open_path` | own new Access | opens `open_path` (shared) | `window_state`: `hidden` (default), `behind`, `front` | quits it |
| `attach_pid` and/or `attach_path` | the **running** instance that has the database open | that file | unchanged | only lets go of it |

- `open_path`: if another Access instance already has the file open, the result contains a warning; use
  `attach_path` to work with that instance.
- `attach_path`: the instance that has this file open. The candidates are found with the Windows Restart Manager
  (who has the file open), without COM, so other Access instances are never called. If two instances have the
  file open, pass `attach_pid` as well.
- `attach_pid`: exactly this instance; it must have a database open. Both given: they must match.
- An instance with a modal dialog open is skipped (a COM call could block).

**Foreground:** by default Access must not become the foreground window; every result has `foreground_ok`.
`window_state: "front"` (own instance) shows Access and brings it to the front, e.g. for screen recordings.
`{"action": "front"}` does the same for the running session, own or attached (e.g. an Access you started yourself).
If Windows refuses, `front` reports an error; bring Access to the front by hand. `allow_foreground: true` allows
the foreground without changing the window. Input stays window messages in every state.
When Access loses the foreground, it has no focus window and keys fail; the next click restores the focus without
bringing Access to the front.

**Screen recordings:** by default input runs at full speed. For a recording, start with `window_state: "front"`
(or attach and call `{"action": "front"}`) and set the pace in two steps: first the **base setting** (how typing,
cursor and pauses relate to each other), then only the **speed** factor.

| Setting | Meaning | Default | Example: tests | Example: recording |
|---|---|---|---|---|
| `typing_cps` | typed characters (or keys) per second | 100 | 100 | 15 |
| `show_cursor` | move the real mouse cursor to each click target (needs the foreground) | false | false | true |
| `cursor_seconds` | seconds for a cursor move over half the screen width (only with `show_cursor`) | 0.6 | – | 0.6 |
| `action_pause` | seconds after each click, key step, combo, dialog answer, open | 0 | 0 | 0.6 |
| `speed` | factor on the base setting: 0.5 = half as fast, 2 = twice as fast | 1 | 1 | 1 |

The cursor moves like a hand: a longer way takes longer, but not in proportion. With `cursor_seconds: 0.6` a tenth
of the screen width takes about 0.33 s, the whole width about 0.76 s. The value is relative to the screen, so it
looks the same on every monitor and scaling. A pause of 0 stays 0 at any speed.

`show_cursor: true` moves the **real** mouse cursor smoothly to each click target (control, combo list row, dialog
button) before the click; the click itself is still a window message at the same point. It needs the foreground
and is off by default; don't use the PC while it runs. While the Access window of the session is not in the
foreground (e.g. Windows refused it), click, combo and dialog answers send nothing and return an error: call
`front` or bring Access to the front by hand. Change the settings during a session with `configure`, e.g.
`{"action": "configure", "speed": 0.5}` (the instance and the form state stay); `status` shows the base setting,
the speed and the effective values. `prepare` steps are never slowed down (preconditions, not shown operation).

## Install

```
uv tool install git+https://github.com/AccessCodeLib/msaccess-ui-pilot
```

or `pip install git+https://github.com/AccessCodeLib/msaccess-ui-pilot`. This puts the command `msaccess-ui-pilot`
on the PATH.

## MCP server

```json
{
  "mcpServers": {
    "msaccess-ui-pilot": {
      "command": "msaccess-ui-pilot",
      "args": ["mcp"]
    }
  }
}
```

Without installing:
`"command": "uvx", "args": ["--from", "git+https://github.com/AccessCodeLib/msaccess-ui-pilot", "msaccess-ui-pilot", "mcp"]`.

Tools: `msaccess_ui_pilot_session`, `_open`, `_prepare`, `_click`, `_keys`, `_combo`, `_state`, `_dialog`, `_menu`.
The tool descriptions explain the arguments.

## Command line

`msaccess-ui-pilot serve` reads one JSON request per line from stdin and writes one JSON response per line to
stdout (UTF-8). Logging goes to stderr.

```
{"id": 1, "cmd": "session", "args": {"action": "start", "attach_pid": 4711}}
{"id": 2, "cmd": "click", "args": {"form": "frmOrders", "control": "cmdSave"}}
{"id": 3, "cmd": "state", "args": {"form": "frmOrders", "controls": ["txtStatus"]}}
{"cmd": "quit"}
```

Responses: `{"id": 1, "ok": true, "result": {...}}`, or `{"id": 1, "ok": false, "error": "...", "result": {...}}`
(`result` only when the command ran and reported a problem, e.g. an open dialog).
Commands: `session`, `open`, `prepare`, `click`, `keys`, `combo`, `state`, `dialog`, `menu` with the arguments of the
MCP tools, and `quit`. The session lives as long as the process; at the end of stdin it is stopped
(an attached instance is only let go).

`msaccess-ui-pilot run steps.json` runs a JSON list of `{"cmd": ..., "args": {...}}` in one process and prints
one response line per step.

PowerShell sketch:

```powershell
$psi = [Diagnostics.ProcessStartInfo]::new('msaccess-ui-pilot', 'serve')
$psi.RedirectStandardInput = $true; $psi.RedirectStandardOutput = $true; $psi.UseShellExecute = $false
$psi.StandardOutputEncoding = [Text.UTF8Encoding]::new($false)
$p = [Diagnostics.Process]::Start($psi)
$in = [IO.StreamWriter]::new($p.StandardInput.BaseStream, [Text.UTF8Encoding]::new($false))
function Invoke-Pilot($cmd, $arguments) {
    $in.WriteLine((@{ cmd = $cmd; args = $arguments } | ConvertTo-Json -Compress -Depth 10)); $in.Flush()
    $p.StandardOutput.ReadLine() | ConvertFrom-Json
}
Invoke-Pilot session @{ action = 'start'; attach_pid = $accessPid }
Invoke-Pilot click @{ form = 'frmOrders'; control = 'cmdSave' }
$in.WriteLine('{"cmd":"quit"}'); $in.Flush(); $p.WaitForExit()
```

## Development and tests

```
git clone https://github.com/AccessCodeLib/msaccess-ui-pilot.git
cd msaccess-ui-pilot
uv venv --python 3.12 .venv
uv pip install --python .venv\Scripts\python.exe -e ".[test]"
.venv\Scripts\python.exe -m pytest
```

Unit tests run without Access. Live tests start their own Access instances (and only end those). They build a
test database in `MSACCESS_UI_PILOT_LIVE_DIR` (default `tests/live-data`); the folder must be a trusted location,
otherwise the tests fail. Every live test runs twice, with overlapping windows and with tabbed documents
(`-k overlapping` or `-k tabbed` for one of them); all of them take about 25 minutes.

```
set MSACCESS_UI_PILOT_LIVE_TESTS=1
set MSACCESS_UI_PILOT_LIVE_DIR=<trusted folder>
.venv\Scripts\python.exe -m pytest tests/test_live.py -v
```

`test_front_window_state` brings Access to the foreground for a moment; `test_screen_recording_pace_and_cursor`
also moves the real mouse cursor. Don't use the PC while these and `test_click_and_keys_after_access_lost_the_foreground`
run. The other tests don't need that, but they fail if you click into their Access windows or into a context menu that
they show on the screen.

## License

MIT, see [LICENSE](LICENSE).
