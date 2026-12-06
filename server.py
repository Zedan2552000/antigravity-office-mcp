"""Unified Engineering & Office MCP Server (24 tools).

Provides Model Context Protocol (MCP) tools bridging AI coding agents with:
- Live Windows COM & GUI automation (Desktop, LabVIEW VI Server/CLI, AutoCAD,
  SolidWorks, Microsoft Excel/Word/PowerPoint, MATLAB Engine)
- Offline document parsing (PDF, DOCX, XLSX/CSV, PPTX)
"""

from __future__ import annotations

import ctypes
from ctypes import wintypes
import io
import json
import os
import re
import subprocess
import tempfile
import time
import traceback
from typing import Any

from mcp.server.fastmcp import FastMCP

# Optional runtime imports are guarded cleanly so importing or listing tools
# works across environments that install only a subset of extras.
try:
    import mss
except ImportError:
    mss = None  # type: ignore[assignment]

try:
    from PIL import Image
except ImportError:
    Image = None  # type: ignore[assignment]

try:
    import pyautogui

    pyautogui.PAUSE = 0.08
    pyautogui.FAILSAFE = True
except ImportError:
    pyautogui = None  # type: ignore[assignment]

try:
    import pythoncom
    import win32com.client
    import win32con
    import win32gui
    import win32process
except ImportError:
    pythoncom = None  # type: ignore[assignment]
    win32com = None  # type: ignore[assignment]
    win32con = None  # type: ignore[assignment]
    win32gui = None  # type: ignore[assignment]
    win32process = None  # type: ignore[assignment]

try:
    import fitz  # PyMuPDF
except ImportError:
    fitz = None  # type: ignore[assignment]

try:
    import docx
except ImportError:
    docx = None  # type: ignore[assignment]

try:
    import pandas as pd
except ImportError:
    pd = None  # type: ignore[assignment]

try:
    from pptx import Presentation
except ImportError:
    Presentation = None  # type: ignore[assignment]

mcp = FastMCP("Engineering-Office-MCP")

LABVIEW_EXE = os.environ.get(
    "LABVIEW_EXE",
    r"C:\Program Files (x86)\National Instruments\LabVIEW 2018\LabVIEW.exe",
)
LABVIEW_CLI = os.environ.get(
    "LABVIEW_CLI",
    r"C:\Program Files (x86)\National Instruments\Shared\LabVIEW CLI\LabVIEWCLI.exe",
)
LABVIEW_VI_METHODS = (
    "OpenFrontPanel",
    "CloseFrontPanel",
    "Run",
    "Abort",
    "SaveInstrument",
    "ReinitializeAllToDefault",
    "GetControlValue",
    "SetControlValue",
    "ExportVIStrings",
)


def _missing_dep(module_obj: Any, package_hint: str) -> str | None:
    """Return an informative error string if an optional dependency is absent."""
    if module_obj is not None:
        return None
    return f"Optional dependency '{package_hint}' is not installed. Run: pip install {package_hint}"


def _is_process_running(exe_name: str) -> bool:
    """Check whether a Windows process executable is currently running."""
    if os.name != "nt":
        return False
    res = subprocess.run(
        ["tasklist", "/FI", f"IMAGENAME eq {exe_name}", "/FO", "CSV", "/NH"],
        capture_output=True,
        text=True,
        check=False,
    )
    return exe_name.lower() in res.stdout.lower()


def _com_connect(
    progid: str,
    process_name: str | None = None,
    prefer_active: bool = True,
    allow_launch: bool = False,
) -> tuple[Any, str | None]:
    """Attach to an active Windows COM server or dispatch it when permitted."""
    if os.name != "nt":
        return None, "Windows COM automation requires a Windows host."
    if dep_err := _missing_dep(win32com, "pywin32"):
        return None, dep_err

    try:
        pythoncom.CoInitialize()
    except Exception:
        pass

    if prefer_active:
        try:
            return win32com.client.GetActiveObject(progid), None
        except Exception:
            pass

    if not allow_launch and process_name and not _is_process_running(process_name):
        return None, f"{process_name} is not currently running."

    try:
        return win32com.client.Dispatch(progid), None
    except Exception as exc:
        return None, str(exc)


def _flag_methods(obj: Any, methods: tuple[str, ...]) -> None:
    """Explicitly mark late-bound COM methods callable for LabVIEW objects."""
    if not hasattr(obj, "_FlagAsMethod"):
        return
    for method in methods:
        try:
            obj._FlagAsMethod(method)
        except Exception:
            pass


def _parse_json_value(raw: str) -> Any:
    """Parse a JSON literal or fall back to raw string text."""
    stripped = raw.strip()
    if not stripped:
        return ""
    try:
        return json.loads(stripped)
    except json.JSONDecodeError:
        return raw


def _desktop_names() -> tuple[str, str]:
    """Return active Win32 WindowStation and Desktop names."""
    if os.name != "nt":
        return "non-windows", "non-windows"
    user32 = ctypes.windll.user32
    kernel32 = ctypes.windll.kernel32
    needed = wintypes.DWORD()

    buf = ctypes.create_unicode_buffer(256)
    user32.GetUserObjectInformationW(
        user32.GetProcessWindowStation(), 2, buf, 512, ctypes.byref(needed)
    )
    winsta = buf.value

    buf_desk = ctypes.create_unicode_buffer(256)
    user32.GetUserObjectInformationW(
        user32.GetThreadDesktop(kernel32.GetCurrentThreadId()),
        2,
        buf_desk,
        512,
        ctypes.byref(needed),
    )
    return winsta, buf_desk.value


def _list_visible_windows(filter_substr: str = "") -> list[dict[str, Any]]:
    """Enumerate visible top-level windows matching an optional substring."""
    if win32gui is None or win32process is None:
        return []
    needle = filter_substr.lower().strip()
    windows: list[dict[str, Any]] = []

    def _callback(hwnd: int, _: Any) -> None:
        if not win32gui.IsWindowVisible(hwnd):
            return
        title = win32gui.GetWindowText(hwnd)
        if not title.strip():
            return
        if needle and needle not in title.lower():
            return
        _, pid = win32process.GetWindowThreadProcessId(hwnd)
        rect = win32gui.GetWindowRect(hwnd)
        windows.append({"hwnd": hwnd, "pid": pid, "title": title, "rect": rect})

    win32gui.EnumWindows(_callback, None)
    return windows


def _focus_hwnd(hwnd: int) -> None:
    """Restore a window if minimized and bring it to the foreground."""
    if win32gui is None or win32con is None or win32process is None:
        raise RuntimeError("pywin32 is required to focus windows.")
    if win32gui.IsIconic(hwnd):
        win32gui.ShowWindow(hwnd, win32con.SW_RESTORE)
    else:
        win32gui.ShowWindow(hwnd, win32con.SW_SHOW)

    fg_hwnd = win32gui.GetForegroundWindow()
    fg_tid = win32process.GetWindowThreadProcessId(fg_hwnd)[0] if fg_hwnd else 0
    cur_tid = ctypes.windll.kernel32.GetCurrentThreadId()
    attached = False
    try:
        if fg_tid and fg_tid != cur_tid:
            attached = bool(ctypes.windll.user32.AttachThreadInput(fg_tid, cur_tid, True))
        win32gui.BringWindowToTop(hwnd)
        win32gui.SetForegroundWindow(hwnd)
    finally:
        if attached:
            ctypes.windll.user32.AttachThreadInput(fg_tid, cur_tid, False)


# ---------------------------------------------------------
# 1. Desktop & Window Management (2 Tools)
# ---------------------------------------------------------
@mcp.tool()
def desktop_context_check() -> str:
    """Inspect active Window Station, Desktop, monitor geometry, and visible windows."""
    if os.name != "nt":
        return "desktop_context_check is only supported on Windows hosts."
    if dep_err := (_missing_dep(mss, "mss") or _missing_dep(win32gui, "pywin32")):
        return dep_err

    winsta, desk = _desktop_names()
    wins = _list_visible_windows()
    with mss.MSS() as sct:
        monitors = sct.monitors
    lines = [
        f"WindowStation: {winsta}",
        f"Desktop: {desk}",
        f"Monitors: {json.dumps(monitors)}",
        f"Visible Windows ({len(wins)}):",
    ]
    for win in wins[:40]:
        lines.append(f"  - [{win['pid']}] {win['title']} (hwnd={win['hwnd']})")
    return "\n".join(lines)


@mcp.tool()
def focus_window(title_substring: str) -> str:
    """Bring the first visible window matching title_substring to the foreground."""
    if os.name != "nt":
        return "focus_window is only supported on Windows hosts."
    if dep_err := _missing_dep(win32gui, "pywin32"):
        return dep_err

    matches = _list_visible_windows(title_substring)
    if not matches:
        return f"No visible window found matching '{title_substring}'."
    target = matches[0]
    try:
        _focus_hwnd(target["hwnd"])
        return f"Focused window: {target['title']} (hwnd={target['hwnd']}, rect={target['rect']})"
    except Exception as exc:
        return f"Failed to focus '{target['title']}': {exc}"


# ---------------------------------------------------------
# 2. LabVIEW Control Suite (10 Tools)
# ---------------------------------------------------------
def _get_labview(launch_if_closed: bool = False) -> tuple[Any, str | None]:
    """Connect to LabVIEW.Application COM server."""
    if not launch_if_closed and not _is_process_running("LabVIEW.exe"):
        return None, "LabVIEW.exe is not running (pass launch_if_closed=True to start it)."
    app, err = _com_connect(
        "LabVIEW.Application",
        process_name="LabVIEW.exe",
        prefer_active=False,
        allow_launch=launch_if_closed,
    )
    if app:
        _flag_methods(app, ("GetVIReference", "BringToFront", "NewProject", "OpenProject"))
    return app, err


def _get_vi(
    vi_path: str, show_front_panel: bool = True, launch_if_closed: bool = True
) -> tuple[Any, Any, str | None]:
    """Attach to a LabVIEW VI reference and optionally open its Front Panel."""
    abs_path = os.path.abspath(vi_path)
    if not os.path.exists(abs_path):
        return None, None, f"VI file not found: {abs_path}"

    app, err = _get_labview(launch_if_closed=launch_if_closed)
    if not app:
        return None, None, f"Could not connect to LabVIEW: {err}"

    try:
        vi = app.GetVIReference(abs_path, "", False, 0)
        _flag_methods(vi, LABVIEW_VI_METHODS)
        if show_front_panel:
            vi.FPWinOpen = True
        return app, vi, None
    except Exception as exc:
        return app, None, f"GetVIReference failed: {exc}"


@mcp.tool()
def labview_status(launch_if_closed: bool = False) -> str:
    """Check LabVIEW COM status, VI Server port, and VIs loaded in memory."""
    app, err = _get_labview(launch_if_closed=launch_if_closed)
    if not app:
        return f"LabVIEW status: {err}"
    try:
        if launch_if_closed:
            app.BringToFront()
        exported = list(app.ExportedVIs or ())
        all_vis = list(getattr(app, "AllVIsInMemory", ()) or ())
        info = {
            "app_name": app.AppName,
            "version": app.Version,
            "version_year": app.VersionYear,
            "vi_server_port": app.VIServerPort,
            "exported_vis": exported,
            "all_vis_count": len(all_vis),
            "all_vis": all_vis[:30],
        }
        return json.dumps(info, indent=2)
    except Exception:
        return f"Error querying LabVIEW status:\n{traceback.format_exc()}"


@mcp.tool()
def labview_open_vi(vi_path: str, bring_to_front: bool = True) -> str:
    """Open a LabVIEW .vi file visibly on screen and bring it to the front."""
    app, vi, err = _get_vi(vi_path, show_front_panel=True, launch_if_closed=True)
    if err:
        return err
    try:
        vi.OpenFrontPanel(True, 1)
        if bring_to_front:
            app.BringToFront()
            matches = _list_visible_windows(os.path.basename(vi_path))
            if matches:
                _focus_hwnd(matches[0]["hwnd"])
        return f"Opened VI '{vi.Name}' (path: {vi.Path}, ExecState={vi.ExecState})."
    except Exception:
        return f"Error opening VI:\n{traceback.format_exc()}"


@mcp.tool()
def labview_list_controls(vi_path: str) -> str:
    """List all Front Panel controls and indicators (name, type, current value) in a VI."""
    _, vi, err = _get_vi(vi_path, show_front_panel=True, launch_if_closed=True)
    if err:
        return err
    tmp_file = os.path.join(tempfile.gettempdir(), f"lv_strings_{os.getpid()}.txt")
    try:
        vi.ExportVIStrings(tmp_file)
        with open(tmp_file, "r", encoding="utf-8", errors="replace") as handle:
            raw = handle.read()
        pattern = re.compile(r'<CONTROL\b[^>]*\btype="([^"]*)"[^>]*\bname="([^"]*)"')
        controls = []
        seen = set()
        for ctrl_type, ctrl_name in pattern.findall(raw):
            if ctrl_name in seen:
                continue
            seen.add(ctrl_name)
            try:
                val = vi.GetControlValue(ctrl_name)
            except Exception as exc:
                val = f"<unreadable: {exc}>"
            controls.append({"name": ctrl_name, "type": ctrl_type, "value": val})
        return json.dumps({"vi": vi.Name, "controls": controls}, indent=2, default=str)
    except Exception:
        return f"Error listing VI controls:\n{traceback.format_exc()}"
    finally:
        if os.path.exists(tmp_file):
            try:
                os.remove(tmp_file)
            except OSError:
                pass


@mcp.tool()
def labview_get_control(vi_path: str, control_name: str) -> str:
    """Read the current value of a named LabVIEW Front Panel control or indicator."""
    _, vi, err = _get_vi(vi_path, show_front_panel=True, launch_if_closed=True)
    if err:
        return err
    try:
        val = vi.GetControlValue(control_name)
        return json.dumps({"vi": vi.Name, "control": control_name, "value": val}, default=str)
    except Exception:
        return f"Error reading control '{control_name}':\n{traceback.format_exc()}"


@mcp.tool()
def labview_set_control(vi_path: str, control_name: str, value_json: str) -> str:
    """Write a JSON-encoded or string value to a named LabVIEW Front Panel control."""
    app, vi, err = _get_vi(vi_path, show_front_panel=True, launch_if_closed=True)
    if err:
        return err
    parsed = _parse_json_value(value_json)
    try:
        vi.SetControlValue(control_name, parsed)
        app.BringToFront()
        verified = vi.GetControlValue(control_name)
        return json.dumps(
            {"vi": vi.Name, "control": control_name, "written": parsed, "verified": verified},
            default=str,
        )
    except Exception:
        return f"Error setting control '{control_name}':\n{traceback.format_exc()}"


@mcp.tool()
def labview_run_vi(vi_path: str, wait_for_completion: bool = False) -> str:
    """Run a top-level VI (set wait_for_completion=False for continuous loops)."""
    app, vi, err = _get_vi(vi_path, show_front_panel=True, launch_if_closed=True)
    if err:
        return err
    try:
        app.BringToFront()
        vi.Run(not wait_for_completion)
        return f"VI '{vi.Name}' Run triggered (async={not wait_for_completion}, ExecState={vi.ExecState})."
    except Exception:
        return f"Error running VI:\n{traceback.format_exc()}"


@mcp.tool()
def labview_abort_vi(vi_path: str, reinit_default: bool = False) -> str:
    """Abort an executing LabVIEW VI and optionally reset controls to defaults."""
    _, vi, err = _get_vi(vi_path, show_front_panel=True, launch_if_closed=False)
    if err:
        return err
    try:
        vi.Abort()
        if reinit_default:
            vi.ReinitializeAllToDefault()
        return f"Aborted VI '{vi.Name}' (reinit_default={reinit_default}, ExecState={vi.ExecState})."
    except Exception:
        return f"Error aborting VI:\n{traceback.format_exc()}"


@mcp.tool()
def labview_capture_vi_window(vi_path: str, output_png: str) -> str:
    """Focus the visible VI Front Panel window and capture it to a PNG file."""
    if dep_err := (_missing_dep(mss, "mss") or _missing_dep(Image, "pillow")):
        return dep_err

    _, vi, err = _get_vi(vi_path, show_front_panel=True, launch_if_closed=True)
    if err:
        return err
    try:
        vi.OpenFrontPanel(True, 1)
        time.sleep(0.25)
        name_hint = os.path.basename(vi_path)
        matches = _list_visible_windows(name_hint) or _list_visible_windows("LabVIEW")
        if not matches:
            return f"Could not find visible window for '{name_hint}'."
        hwnd = matches[0]["hwnd"]
        _focus_hwnd(hwnd)
        time.sleep(0.2)
        left, top, right, bottom = win32gui.GetWindowRect(hwnd)
        region = {
            "left": left,
            "top": top,
            "width": max(1, right - left),
            "height": max(1, bottom - top),
        }
        os.makedirs(os.path.dirname(os.path.abspath(output_png)), exist_ok=True)
        with mss.MSS() as sct:
            shot = sct.grab(region)
            img = Image.frombytes("RGB", shot.size, shot.bgra, "raw", "BGRX")
            img.save(output_png)
        return (
            f"Captured VI window '{matches[0]['title']}' to {output_png} "
            f"({region['width']}x{region['height']})."
        )
    except Exception:
        return f"Error capturing VI window:\n{traceback.format_exc()}"


@mcp.tool()
def labview_cli_op(operation: str, args_json: str = "[]") -> str:
    """Execute a LabVIEWCLI.exe operation (RunVI, MassCompile, RunVIAnalyzer, CloseLabVIEW)."""
    if not os.path.exists(LABVIEW_CLI):
        return f"LabVIEWCLI.exe not found at {LABVIEW_CLI} (set LABVIEW_CLI env var to override)."
    try:
        extra_args = json.loads(args_json)
        if not isinstance(extra_args, list):
            return "args_json must decode to a JSON array of strings."
    except json.JSONDecodeError as exc:
        return f"Invalid args_json: {exc}"

    cmd = [LABVIEW_CLI, "-OperationName", operation, *[str(a) for a in extra_args]]
    try:
        res = subprocess.run(cmd, capture_output=True, text=True, timeout=180, check=False)
        return f"ExitCode: {res.returncode}\nSTDOUT:\n{res.stdout}\nSTDERR:\n{res.stderr}"
    except Exception:
        return f"LabVIEWCLI execution failed:\n{traceback.format_exc()}"


@mcp.tool()
def labview_quickdrop_sequence(actions_json: str, window_substring: str = "LabVIEW") -> str:
    """Run live GUI Quick Drop and hotkey steps inside a focused LabVIEW window."""
    if dep_err := (_missing_dep(pyautogui, "pyautogui") or _missing_dep(win32gui, "pywin32")):
        return dep_err

    matches = _list_visible_windows(window_substring)
    if not matches:
        return f"No visible LabVIEW window found matching '{window_substring}'."
    try:
        actions = json.loads(actions_json)
        if not isinstance(actions, list):
            return "actions_json must be a JSON array."
    except json.JSONDecodeError as exc:
        return f"Invalid actions_json: {exc}"

    _focus_hwnd(matches[0]["hwnd"])
    time.sleep(0.2)
    executed = 0
    try:
        for step in actions:
            kind = step.get("type", "")
            if kind == "hotkey":
                pyautogui.hotkey(*step["keys"])
            elif kind == "quickdrop":
                pyautogui.hotkey("ctrl", "space")
                time.sleep(0.35)
                pyautogui.write(str(step["shortcut"]), interval=0.02)
                time.sleep(0.2)
                pyautogui.press("enter")
                time.sleep(0.2)
                if "click_x" in step and "click_y" in step:
                    pyautogui.click(int(step["click_x"]), int(step["click_y"]))
            elif kind == "click":
                pyautogui.click(
                    int(step["x"]),
                    int(step["y"]),
                    clicks=int(step.get("clicks", 1)),
                    button=str(step.get("button", "left")),
                )
            elif kind == "drag":
                pyautogui.moveTo(int(step["x1"]), int(step["y1"]))
                pyautogui.dragTo(
                    int(step["x2"]),
                    int(step["y2"]),
                    duration=float(step.get("duration", 0.25)),
                    button="left",
                )
            elif kind == "type":
                pyautogui.write(str(step["text"]), interval=float(step.get("interval", 0.02)))
            elif kind == "wait":
                time.sleep(float(step.get("seconds", 0.3)))
            else:
                return f"Unknown action type '{kind}' after {executed} steps."
            executed += 1
        return f"Executed {executed} QuickDrop/UI step(s) on '{matches[0]['title']}'."
    except Exception:
        return f"Failed at step {executed}:\n{traceback.format_exc()}"


# ---------------------------------------------------------
# 3. AutoCAD Live Control (2 Tools)
# ---------------------------------------------------------
@mcp.tool()
def autocad_status(launch_if_closed: bool = False) -> str:
    """Check AutoCAD COM availability and active drawing details."""
    app, err = _com_connect(
        "AutoCAD.Application",
        process_name="acad.exe",
        prefer_active=True,
        allow_launch=launch_if_closed,
    )
    if not app:
        return f"AutoCAD status: {err}"
    try:
        app.Visible = True
        doc = app.ActiveDocument
        return json.dumps(
            {
                "name": app.Name,
                "version": app.Version,
                "active_document": doc.Name if doc else None,
                "documents_count": app.Documents.Count,
                "model_space_entities": doc.ModelSpace.Count if doc else 0,
            },
            indent=2,
        )
    except Exception:
        return f"Error querying AutoCAD:\n{traceback.format_exc()}"


@mcp.tool()
def autocad_send_command(command: str) -> str:
    """Send a live command string directly to the active AutoCAD drawing prompt."""
    app, err = _com_connect(
        "AutoCAD.Application",
        process_name="acad.exe",
        prefer_active=True,
        allow_launch=False,
    )
    if not app:
        return f"AutoCAD not reachable: {err}"
    try:
        doc = app.ActiveDocument
        try:
            doc_name = doc.Name
        except Exception:
            doc_name = "ActiveDocument"
        cmd_line = command if command.endswith("\n") else f"{command}\n"
        doc.SendCommand(cmd_line)
        return f"Sent command to '{doc_name}': {command!r}"
    except Exception:
        return f"Failed to send AutoCAD command:\n{traceback.format_exc()}"


# ---------------------------------------------------------
# 4. Microsoft Office Live Screen Control (3 Tools)
# ---------------------------------------------------------
@mcp.tool()
def office_live_status() -> str:
    """List currently open Excel workbooks, Word documents, and PowerPoint decks."""
    status: dict[str, Any] = {}
    configs = [
        ("excel", "Excel.Application", "Workbooks"),
        ("word", "Word.Application", "Documents"),
        ("powerpoint", "PowerPoint.Application", "Presentations"),
    ]
    for label, progid, collection_attr in configs:
        app, err = _com_connect(progid, prefer_active=True, allow_launch=False)
        if not app:
            status[label] = {"running": False, "detail": err}
            continue
        try:
            items = [item.Name for item in getattr(app, collection_attr)]
            status[label] = {"running": True, "open_files": items}
        except Exception as exc:
            status[label] = {"running": True, "error": str(exc)}
    return json.dumps(status, indent=2)


@mcp.tool()
def excel_live_write(
    cell: str,
    value_json: str,
    sheet_name: str | None = None,
    workbook_name: str | None = None,
) -> str:
    """Write a value live into an open Microsoft Excel cell on screen."""
    app, err = _com_connect("Excel.Application", prefer_active=True, allow_launch=False)
    if not app:
        return f"Excel is not open: {err}"
    try:
        wb = app.Workbooks(workbook_name) if workbook_name else app.ActiveWorkbook
        if not wb:
            return "No active Excel workbook found."
        ws = wb.Sheets(sheet_name) if sheet_name else wb.ActiveSheet
        val = _parse_json_value(value_json)
        ws.Range(cell).Value = val
        return f"Updated {wb.Name} [{ws.Name}]!{cell} = {val!r}"
    except Exception:
        return f"Excel live write failed:\n{traceback.format_exc()}"


@mcp.tool()
def word_live_insert(text: str, doc_name: str | None = None, at_end: bool = True) -> str:
    """Insert text live into an open Microsoft Word document on screen."""
    app, err = _com_connect("Word.Application", prefer_active=True, allow_launch=False)
    if not app:
        return f"Word is not open: {err}"
    try:
        doc = app.Documents(doc_name) if doc_name else app.ActiveDocument
        if not doc:
            return "No active Word document found."
        if at_end:
            rng = doc.Content
            rng.Collapse(0)  # wdCollapseEnd
            rng.InsertAfter(text)
        else:
            app.Selection.TypeText(text)
        return f"Inserted {len(text)} char(s) into '{doc.Name}'."
    except Exception:
        return f"Word live insert failed:\n{traceback.format_exc()}"


# ---------------------------------------------------------
# 5. SolidWorks & MATLAB Engineering Bridges (3 Tools)
# ---------------------------------------------------------
@mcp.tool()
def solidworks_status() -> str:
    """Check if SolidWorks is running and accessible via COM."""
    app, err = _com_connect(
        "SldWorks.Application", process_name="SLDWORKS.exe", allow_launch=True
    )
    if app:
        return "SolidWorks is accessible."
    return f"Could not connect to SolidWorks: {err}"


@mcp.tool()
def solidworks_new_part() -> str:
    """Create a new part document in SolidWorks."""
    app, err = _com_connect(
        "SldWorks.Application", process_name="SLDWORKS.exe", allow_launch=True
    )
    if not app:
        return f"Error connecting: {err}"
    try:
        doc = app.NewDocument("", 1, 0, 0)
        return (
            "New part created successfully in SolidWorks."
            if doc
            else "Failed to create part (returned null)."
        )
    except Exception:
        return f"Failed to create part: {traceback.format_exc()}"


def _get_matlab() -> tuple[Any, str | None]:
    try:
        import matlab.engine  # type: ignore[import-not-found]

        sessions = matlab.engine.find_matlab()
        return (
            matlab.engine.connect_matlab(sessions[0])
            if sessions
            else matlab.engine.start_matlab(),
            None,
        )
    except ImportError:
        return (
            None,
            "MATLAB Engine API for Python (matlab.engine) is not installed. Run setup.py inside matlabroot/extern/engines/python.",
        )
    except Exception as exc:
        return None, str(exc)


@mcp.tool()
def matlab_eval(command: str) -> str:
    """Evaluate a mathematical command or script in a local MATLAB Engine session."""
    eng, err = _get_matlab()
    if not eng:
        return f"Failed to connect to MATLAB: {err}"
    try:
        out = io.StringIO()
        err_io = io.StringIO()
        eng.eval(command, nargout=0, stdout=out, stderr=err_io)
        return f"Output:\n{out.getvalue()}\nErrors:\n{err_io.getvalue()}"
    except Exception:
        return f"Error executing MATLAB command: {traceback.format_exc()}"


# ---------------------------------------------------------
# 6. Offline Office & PDF Document Parsers (4 Tools)
# ---------------------------------------------------------
@mcp.tool()
def extract_pdf_text(file_path: str) -> str:
    """Extract full text from a PDF document."""
    if dep_err := _missing_dep(fitz, "PyMuPDF"):
        return dep_err
    if not os.path.exists(file_path):
        return f"Error: File not found at {file_path}"
    try:
        with fitz.open(file_path) as doc:
            return "".join(page.get_text() for page in doc)
    except Exception as exc:
        return f"Error reading PDF: {exc}"


@mcp.tool()
def read_word_document(file_path: str) -> str:
    """Read all non-empty paragraphs from a Microsoft Word (.docx) document."""
    if dep_err := _missing_dep(docx, "python-docx"):
        return dep_err
    if not os.path.exists(file_path):
        return f"Error: File not found at {file_path}"
    try:
        document = docx.Document(file_path)
        return "\n".join(para.text for para in document.paragraphs if para.text.strip())
    except Exception as exc:
        return f"Error reading Word document: {exc}"


@mcp.tool()
def read_excel_spreadsheet(file_path: str, sheet_name: str | None = None) -> str:
    """Read rows from an Excel (.xlsx) or CSV (.csv) spreadsheet as JSON records."""
    if dep_err := _missing_dep(pd, "pandas openpyxl"):
        return dep_err
    if not os.path.exists(file_path):
        return f"Error: File not found at {file_path}"
    try:
        if file_path.lower().endswith(".csv"):
            df = pd.read_csv(file_path)
        else:
            df = pd.read_excel(file_path, sheet_name=sheet_name if sheet_name is not None else 0)
        return df.to_json(orient="records")
    except Exception as exc:
        return f"Error reading spreadsheet: {exc}"


@mcp.tool()
def read_powerpoint_presentation(file_path: str) -> str:
    """Extract slide text from a Microsoft PowerPoint (.pptx) presentation."""
    if dep_err := _missing_dep(Presentation, "python-pptx"):
        return dep_err
    if not os.path.exists(file_path):
        return f"Error: File not found at {file_path}"
    try:
        prs = Presentation(file_path)
        slides_text: list[str] = []
        for idx, slide in enumerate(prs.slides, start=1):
            lines = [f"--- Slide {idx} ---"]
            for shape in slide.shapes:
                if hasattr(shape, "text") and shape.text.strip():
                    lines.append(shape.text)
            slides_text.append("\n".join(lines))
        return "\n\n".join(slides_text)
    except Exception as exc:
        return f"Error reading PowerPoint: {exc}"


def main() -> None:
    """Run the unified Engineering & Office MCP server over stdio."""
    mcp.run()


if __name__ == "__main__":
    main()
