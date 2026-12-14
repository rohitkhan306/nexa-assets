"""
adobe_illustrator.py — Master Adobe Illustrator Automation, Scripting & Live AI Guidance Engine
=============================================================================================
Provides complete control and interactive coaching for Adobe Illustrator:
1. Live Screen Coaching (`guide`): Captures current screen + inspects active document/selection
   telemetry via COM, then explains clearly in the user's language what tool/shortcut/steps to use.
2. Keyboard & Mouse Hybrid Control (`select_tool`, `shortcut`, `panel`, `canvas_drag`, `canvas_click`,
   `ui_click`): Focuses Illustrator window and sends exact shortcuts or vision-guided clicks/drags.
3. Exact Vector Automation via Windows COM + ExtendScript JSX (`DoJavaScript`):
   - `launch`, `status`, `new_document` (presets or custom dimensions in px/pt/mm/cm/in, RGB/CMYK)
   - `draw_shape` (rectangle, rounded_rect, ellipse, polygon, star, line) with Hex/RGB colors
   - `add_text`, `style_selection`, `transform_selection`, `align_to_artboard`, `create_grid`
   - `execute_menu`, `pathfinder` (`unite`, `minus_front`, `intersect`, `exclude`), `clipping_mask`, `outline_text`
   - `export` (PNG transparent/300dpi, SVG, PDF, JPG, AI) and `run_jsx` for any custom script.
"""
from __future__ import annotations

import ctypes
import json
import os
import platform
import shutil
import subprocess
import tempfile
import time
import uuid
from pathlib import Path
from typing import Any, Dict, List, Optional, Tuple

_IS_WIN = platform.system() == "Windows"
_DESKTOP = Path.home() / "Desktop"


# ── Tool Shortcuts, Panel Toggles & Menu Command Tables ──────────────────────

TOOL_SHORTCUTS: Dict[str, Tuple[str, str]] = {
    "selection":        ("v",       "Selection Tool (মুভ ও পুরো অবজেক্ট সিলেক্ট)"),
    "v":                ("v",       "Selection Tool"),
    "direct_selection": ("a",       "Direct Selection Tool (অ্যাঙ্কর পয়েন্ট ও পাথ এডিট)"),
    "a":                ("a",       "Direct Selection Tool"),
    "magic_wand":       ("y",       "Magic Wand Tool (একই কালার/ফিল সিলেক্ট)"),
    "lasso":            ("q",       "Lasso Tool (ফ্রি-হ্যান্ড পয়েন্ট সিলেক্ট)"),
    "pen":              ("p",       "Pen Tool (নিখুঁত ভেক্টর পাথ আঁকা)"),
    "p":                ("p",       "Pen Tool"),
    "add_anchor":       ("=",       "Add Anchor Point Tool (+)"),
    "delete_anchor":    ("-",       "Delete Anchor Point Tool (-)"),
    "anchor_point":     ("shift+c", "Anchor Point Tool (কার্ভ কনভার্ট/ভাঙা)"),
    "curvature":        ("shift+`", "Curvature Tool (সহজে মসৃণ কার্ভ আঁকা)"),
    "type":             ("t",       "Type Tool (টেক্সট লেখা)"),
    "t":                ("t",       "Type Tool"),
    "line":             ("\\",      "Line Segment Tool"),
    "rectangle":        ("m",       "Rectangle Tool (Shift ধরলে Square)"),
    "m":                ("m",       "Rectangle Tool"),
    "ellipse":          ("l",       "Ellipse / Circle Tool (Shift ধরলে Circle)"),
    "l":                ("l",       "Ellipse Tool"),
    "brush":            ("b",       "Paintbrush Tool"),
    "pencil":           ("n",       "Pencil Tool (ফ্রি-হ্যান্ড পাথ)"),
    "blob_brush":       ("shift+b", "Blob Brush Tool"),
    "eraser":           ("shift+e", "Eraser Tool"),
    "scissors":         ("c",       "Scissors Tool (পাথ কাটা)"),
    "rotate":           ("r",       "Rotate Tool"),
    "reflect":          ("o",       "Reflect Tool"),
    "scale":            ("s",       "Scale Tool"),
    "width":            ("shift+w", "Width Tool (স্ট্রোকের প্রস্থ কম-বেশি করা)"),
    "shape_builder":    ("shift+m", "Shape Builder Tool (শেপ জোড়া/কাটা — Alt ধরে কাটে)"),
    "free_transform":   ("e",       "Free Transform Tool"),
    "gradient":         ("g",       "Gradient Tool"),
    "eyedropper":       ("i",       "Eyedropper Tool (অন্য অবজেক্ট থেকে কালার/ফন্ট কপি)"),
    "blend":            ("w",       "Blend Tool"),
    "artboard":         ("shift+o", "Artboard Tool (আর্টবোর্ড রিসাইজ/নতুন তৈরি)"),
    "zoom":             ("z",       "Zoom Tool"),
    "hand":             ("h",       "Hand Tool (ক্যানভাস সরানো)"),
}

ACTION_SHORTCUTS: Dict[str, str] = {
    "undo":                 "ctrl+z",
    "redo":                 "ctrl+shift+z",
    "copy":                 "ctrl+c",
    "cut":                  "ctrl+x",
    "paste":                "ctrl+v",
    "paste_in_front":       "ctrl+f",
    "paste_in_back":        "ctrl+b",
    "paste_in_place":       "ctrl+shift+v",
    "select_all":           "ctrl+a",
    "deselect":             "ctrl+shift+a",
    "group":                "ctrl+g",
    "ungroup":              "ctrl+shift+g",
    "lock":                 "ctrl+2",
    "unlock_all":           "ctrl+alt+2",
    "hide":                 "ctrl+3",
    "show_all":             "ctrl+alt+3",
    "bring_to_front":       "ctrl+shift+]",
    "bring_forward":        "ctrl+]",
    "send_backward":        "ctrl+[",
    "send_to_back":         "ctrl+shift+[",
    "join":                 "ctrl+j",
    "average":              "ctrl+alt+j",
    "clipping_mask":        "ctrl+7",
    "release_clipping_mask":"ctrl+alt+7",
    "compound_path":        "ctrl+8",
    "release_compound_path":"ctrl+alt+8",
    "create_outlines":      "ctrl+shift+o",
    "outline_text":         "ctrl+shift+o",
    "transform_again":      "ctrl+d",
    "repeat_last":          "ctrl+d",
    "fit_artboard":         "ctrl+0",
    "fit_all_artboards":    "ctrl+alt+0",
    "actual_size":          "ctrl+1",
    "zoom_in":              "ctrl+=",
    "zoom_out":             "ctrl+-",
    "rulers":               "ctrl+r",
    "smart_guides":         "ctrl+u",
    "outline_mode":         "ctrl+y",
    "bounding_box":         "ctrl+shift+b",
    "grid":                 "ctrl+'",
    "snap_to_grid":         "ctrl+shift+'",
    "swap_fill_stroke":     "shift+x",
    "default_colors":       "d",
    "none_color":           "/",
    "save":                 "ctrl+s",
    "save_as":              "ctrl+shift+s",
    "export_screens":       "ctrl+alt+e",
    "export_web":           "ctrl+alt+shift+s",
    "place":                "ctrl+shift+p",
    "new_document":         "ctrl+n",
    "open_document":        "ctrl+o",
}

PANEL_SHORTCUTS: Dict[str, str] = {
    "layers":      "f7",
    "color":       "f6",
    "brushes":     "f5",
    "align":       "shift+f7",
    "pathfinder":  "ctrl+shift+f9",
    "gradient":    "ctrl+f9",
    "stroke":      "ctrl+f10",
    "appearance":  "shift+f6",
    "character":   "ctrl+t",
    "paragraph":   "ctrl+alt+t",
    "transform":   "shift+f8",
    "symbols":     "ctrl+shift+f11",
    "transparency":"ctrl+shift+f10",
    "graphic_styles": "shift+f5",
}

ILLUSTRATOR_MENU_COMMANDS: Dict[str, str] = {
    "group":                 "group",
    "ungroup":               "ungroup",
    "expand":                "Expand3",
    "expand_appearance":     "expandStyle",
    "outline_text":          "outline",
    "create_outlines":       "outline",
    "clipping_mask":         "makeMask",
    "release_clipping_mask": "releaseMask",
    "unite":                 "Live Pathfinder Add",
    "pathfinder_unite":      "Live Pathfinder Add",
    "minus_front":           "Live Pathfinder Subtract",
    "intersect":             "Live Pathfinder Intersect",
    "exclude":               "Live Pathfinder Exclude",
    "divide":                "Live Pathfinder Divide",
    "fit_artboard":          "fitin",
    "bring_to_front":        "sendToFront",
    "send_to_back":          "sendToBack",
}

DOC_PRESETS: Dict[str, Dict[str, Any]] = {
    "a4":               {"width": 210,  "height": 297,  "unit": "mm", "color_mode": "CMYK"},
    "letter":           {"width": 8.5,  "height": 11.0, "unit": "in", "color_mode": "CMYK"},
    "legal":            {"width": 8.5,  "height": 14.0, "unit": "in", "color_mode": "CMYK"},
    "a3":               {"width": 297,  "height": 420,  "unit": "mm", "color_mode": "CMYK"},
    "poster_a3":        {"width": 297,  "height": 420,  "unit": "mm", "color_mode": "CMYK"},
    "business_card":    {"width": 3.5,  "height": 2.0,  "unit": "in", "color_mode": "CMYK"},
    "square_1080":      {"width": 1080, "height": 1080, "unit": "px", "color_mode": "RGB"},
    "instagram_post":   {"width": 1080, "height": 1080, "unit": "px", "color_mode": "RGB"},
    "instagram_story":  {"width": 1080, "height": 1920, "unit": "px", "color_mode": "RGB"},
    "youtube_thumbnail":{"width": 1280, "height": 720,  "unit": "px", "color_mode": "RGB"},
    "facebook_cover":   {"width": 851,  "height": 315,  "unit": "px", "color_mode": "RGB"},
    "logo_1000":        {"width": 1000, "height": 1000, "unit": "px", "color_mode": "RGB"},
    "banner":           {"width": 1920, "height": 1080, "unit": "px", "color_mode": "RGB"},
    "hd":               {"width": 1920, "height": 1080, "unit": "px", "color_mode": "RGB"},
}

TROUBLESHOOTING_TIPS: Dict[str, str] = {
    "bounding_box": "অবজেক্ট সিলেক্ট করলে রিসাইজ হ্যান্ডেল (Bounding Box) না দেখা গেলে `Ctrl+Shift+B` চাপুন (Show Bounding Box)।",
    "outline":      "সব অবজেক্ট শুধু সাদা-কালো আউটলাইন হয়ে গেলে `Ctrl+Y` চাপুন (GPU/CPU Preview মোডে ফিরে আসবে)।",
    "smart_guides": "অবজেক্ট সঠিকভাবে অ্যালাইন করতে গোলাপি গাইডলাইন চাইলে `Ctrl+U` চেপে Smart Guides চালু করুন।",
    "pen_curve":    "Pen Tool (`P`) দিয়ে আঁকার সময় পরের হ্যান্ডেল ভাঙতে চাইলে `Alt` চেপে অ্যাঙ্কর পয়েন্টে ক্লিক করুন, অথবা `Shift+C` (Anchor Point Tool) নিন।",
    "shape_builder":"একসাথে একাধিক শেপ সিলেক্ট (`V`) করে `Shift+M` (Shape Builder) নিন—টানলে জোড়া লাগবে, আর `Alt` চেপে টানলে অংশ কেটে যাবে।",
    "clipping_mask":"উপরে মাস্কিং শেপ আর নিচে ছবি/অবজেক্ট রেখে দুটো সিলেক্ট করে `Ctrl+7` চাপলে Clipping Mask হবে (`Ctrl+Alt+7` দিয়ে Release)।",
    "create_outlines":"প্রিন্টে ফন্ট না ভাঙার জন্য টেক্সট সিলেক্ট করে `Ctrl+Shift+O` চেপে Create Outlines করুন।",
    "artboard":     "`Shift+O` চেপে Artboard Tool নিলে আর্টবোর্ড ছোট-বড়, নতুন আর্টবোর্ড যোগ বা ডিলিট করা যায়।",
}


# ── Helpers ───────────────────────────────────────────────────────────────────

def _find_illustrator_exe() -> Optional[Path]:
    if not _IS_WIN:
        return None
    which_p = shutil.which("Illustrator.exe")
    if which_p:
        return Path(which_p)
    adobe_dir = Path(r"C:\Program Files\Adobe")
    if adobe_dir.exists():
        # Prefer newest version directory cleanly
        dirs = sorted(adobe_dir.glob("Adobe Illustrator*"), reverse=True)
        for d in dirs:
            exe = d / "Support Files" / "Contents" / "Windows" / "Illustrator.exe"
            if exe.exists():
                return exe
    return None


def _get_illustrator_pids() -> set[int]:
    pids: set[int] = set()
    try:
        import psutil
        for proc in psutil.process_iter(["pid", "name"]):
            pname = (proc.info.get("name") or "").lower().strip()
            if pname in ("illustrator.exe", "adobe illustrator"):
                pids.add(int(proc.info["pid"]))
    except Exception:
        pass
    return pids


def _is_illustrator_running() -> bool:
    """Return True strictly when the main Illustrator.exe desktop process is running."""
    return bool(_get_illustrator_pids())


def _find_illustrator_window() -> Tuple[bool, str]:
    """Return (has_visible_window, title) strictly owned by a running Illustrator.exe PID."""
    if not _IS_WIN:
        return (False, "")
    ai_pids = _get_illustrator_pids()
    if not ai_pids:
        return (False, "")
    try:
        user32 = ctypes.windll.user32
        found: List[str] = []
        WNDENUMPROC = ctypes.WINFUNCTYPE(ctypes.c_bool, ctypes.c_void_p, ctypes.c_void_p)

        def _cb(hwnd, _lparam):
            if not user32.IsWindowVisible(hwnd):
                return True
            tlen = user32.GetWindowTextLengthW(hwnd)
            if tlen <= 0:
                return True
            pid = ctypes.c_ulong(0)
            user32.GetWindowThreadProcessId(hwnd, ctypes.byref(pid))
            if int(pid.value) in ai_pids:
                buf = ctypes.create_unicode_buffer(tlen + 1)
                user32.GetWindowTextW(hwnd, buf, tlen + 1)
                if buf.value.strip():
                    found.append(buf.value.strip())
                    return False
            return True

        user32.EnumWindows(WNDENUMPROC(_cb), 0)
        if found:
            return (True, found[0])
    except Exception:
        pass
    return (False, "")


def _get_illustrator_com(launch_if_needed: bool = False):
    if not _IS_WIN:
        return None
    import win32com.client
    if _is_illustrator_running():
        for progid in ("Illustrator.Application", "Illustrator.Application.29"):
            try:
                return win32com.client.GetActiveObject(progid)
            except Exception:
                pass
        if not launch_if_needed:
            return None
    if launch_if_needed:
        exe = _find_illustrator_exe()
        if exe and exe.exists() and not _find_illustrator_window()[0]:
            subprocess.Popen([str(exe)], stdout=subprocess.DEVNULL, stderr=subprocess.DEVNULL)
            for _ in range(20):
                time.sleep(1.0)
                if _find_illustrator_window()[0]:
                    for progid in ("Illustrator.Application", "Illustrator.Application.29"):
                        try:
                            return win32com.client.GetActiveObject(progid)
                        except Exception:
                            pass
                    break
        for progid in ("Illustrator.Application", "Illustrator.Application.29"):
            try:
                return win32com.client.GetActiveObject(progid)
            except Exception:
                pass
    return None


def _run_jsx_via_cli(jsx_code: str, exe: Path, timeout: float = 12.0) -> Optional[str]:
    """IPC fallback: pass a temporary wrapper .jsx directly to Illustrator.exe single-instance IPC."""
    tmp_dir = Path(tempfile.gettempdir())
    token = uuid.uuid4().hex[:10]
    jsx_path = tmp_dir / f"nexa_ai_{token}.jsx"
    out_path = tmp_dir / f"nexa_ai_{token}_out.txt"
    win_out = str(out_path).replace("\\", "/")
    wrapper = (
        f"var _outFile = new File({_esc_jsx(win_out)});\n"
        f"try {{\n"
        f"    var _r = eval({json.dumps(jsx_code)});\n"
        f"    _outFile.encoding = 'UTF-8';\n"
        f"    _outFile.open('w');\n"
        f"    _outFile.write(_r !== undefined && _r !== null ? String(_r) : 'ExtendScript executed successfully.');\n"
        f"    _outFile.close();\n"
        f"}} catch (_e) {{\n"
        f"    _outFile.encoding = 'UTF-8';\n"
        f"    _outFile.open('w');\n"
        f"    _outFile.write('ExtendScript execution error: ' + _e);\n"
        f"    _outFile.close();\n"
        f"}}\n"
    )
    try:
        jsx_path.write_text(wrapper, encoding="utf-8")
        subprocess.Popen([str(exe), str(jsx_path)], stdout=subprocess.DEVNULL, stderr=subprocess.DEVNULL)
        deadline = time.time() + max(2.0, float(timeout))
        while time.time() < deadline:
            if out_path.exists():
                time.sleep(0.08)
                return out_path.read_text(encoding="utf-8", errors="replace").strip()
            time.sleep(0.15)
        return None
    except Exception as e:
        return f"Illustrator CLI JSX fallback error: {e}"
    finally:
        for p in (jsx_path, out_path):
            try:
                if p.exists():
                    p.unlink()
            except Exception:
                pass


def _focus_illustrator_window() -> bool:
    try:
        from actions.computer_control import _focus_window
        res = _focus_window("Adobe Illustrator")
        if "Focused" in str(res) or "Activated" in str(res):
            time.sleep(0.15)
            return True
        res2 = _focus_window("Illustrator")
        if "Focused" in str(res2) or "Activated" in str(res2):
            time.sleep(0.15)
            return True
    except Exception:
        pass
    return False


def _send_hotkey_combo(combo: str) -> str:
    import pyautogui
    parts = [k.strip().lower() for k in str(combo).split("+") if k.strip()]
    if not parts:
        return "No keys provided."
    # Preserve literal '+' if someone wants zoom_in ('=')
    if len(parts) == 1:
        pyautogui.press(parts[0])
    else:
        pyautogui.hotkey(*parts)
    return f"Pressed {'+'.join(parts)}"


def _hex_to_rgb(color_val: Any, default: Tuple[int, int, int] = (56, 189, 248)) -> Tuple[int, int, int]:
    if isinstance(color_val, (list, tuple)) and len(color_val) >= 3:
        return (int(color_val[0]), int(color_val[1]), int(color_val[2]))
    s = str(color_val or "").strip().lstrip("#")
    if len(s) == 6:
        try:
            return (int(s[0:2], 16), int(s[2:4], 16), int(s[4:6], 16))
        except ValueError:
            pass
    named = {
        "red": (239, 68, 68), "blue": (59, 130, 246), "green": (34, 197, 94),
        "yellow": (250, 204, 21), "orange": (249, 115, 22), "purple": (168, 85, 247),
        "pink": (236, 72, 153), "cyan": (6, 182, 212), "teal": (20, 184, 166),
        "black": (0, 0, 0), "white": (255, 255, 255), "gray": (148, 163, 184),
        "gold": (234, 179, 8), "navy": (30, 58, 138),
    }
    return named.get(s.lower(), default)


def _unit_to_pt(val: float, unit: str) -> float:
    u = str(unit or "pt").lower().strip()
    factors = {"pt": 1.0, "px": 1.0, "in": 72.0, "inch": 72.0, "mm": 72.0 / 25.4, "cm": 72.0 / 2.54}
    return float(val) * factors.get(u, 1.0)


def _esc_jsx(text: str) -> str:
    return json.dumps(str(text or ""))


def _jsx_color_helper() -> str:
    """Shared ExtendScript helper creating CMYKColor or RGBColor matching active doc color space."""
    return """
        function makeCol(r, g, b) {
            if (app.activeDocument.documentColorSpace === DocumentColorSpace.CMYK) {
                var cmyk = new CMYKColor();
                var rn = r / 255, gn = g / 255, bn = b / 255;
                var k = 1 - Math.max(rn, gn, bn);
                if (k >= 1) { cmyk.cyan = 0; cmyk.magenta = 0; cmyk.yellow = 0; cmyk.black = 100; }
                else {
                    cmyk.cyan = ((1 - rn - k) / (1 - k)) * 100;
                    cmyk.magenta = ((1 - gn - k) / (1 - k)) * 100;
                    cmyk.yellow = ((1 - bn - k) / (1 - k)) * 100;
                    cmyk.black = k * 100;
                }
                return cmyk;
            }
            var rgb = new RGBColor();
            rgb.red = r; rgb.green = g; rgb.blue = b;
            return rgb;
        }
    """


def _run_jsx(jsx_code: str, launch_if_needed: bool = False) -> str:
    if not _IS_WIN:
        return "Adobe Illustrator COM automation is supported on Windows."
    app = _get_illustrator_com(launch_if_needed=launch_if_needed)
    if app is not None:
        try:
            res = app.DoJavaScript(jsx_code)
            return str(res) if res is not None else "ExtendScript executed successfully."
        except Exception as e:
            return f"ExtendScript execution error: {e}"

    exe = _find_illustrator_exe()
    has_win, _ = _find_illustrator_window()
    if exe and exe.exists() and (has_win or launch_if_needed):
        cli_res = _run_jsx_via_cli(jsx_code, exe, timeout=20.0 if launch_if_needed else 10.0)
        if cli_res is not None:
            return cli_res

    return "Adobe Illustrator active window/COM is not ready yet. Call action='launch' or open an Illustrator document first."


# ── Core Operations ───────────────────────────────────────────────────────────

def illustrator_status() -> str:
    """Return live Adobe Illustrator installation, process, window, COM & active document telemetry."""
    exe = _find_illustrator_exe()
    running = _is_illustrator_running()
    has_win, win_title = _find_illustrator_window()
    com_obj = _get_illustrator_com(launch_if_needed=False) if running else None
    info: Dict[str, Any] = {
        "installed": bool(exe),
        "exe_path": str(exe) if exe else "",
        "running": running,
        "window_open": has_win,
        "window_title": win_title,
        "com_connected": com_obj is not None,
    }
    if running and _IS_WIN and (com_obj is not None or has_win):
        jsx = r"""
        (function() {
            function q(s) {
                return '"' + String(s || '').replace(/\\/g, '\\\\').replace(/"/g, '\\"').replace(/\r|\n/g, ' ') + '"';
            }
            if (app.documents.length === 0) {
                return '{"open_documents":0}';
            }
            var doc = app.activeDocument;
            var ab = doc.artboards[doc.artboards.getActiveArtboardIndex()].artboardRect;
            var sel = doc.selection;
            var selTypes = [];
            if (sel && sel.length) {
                for (var i = 0; i < Math.min(sel.length, 5); i++) {
                    selTypes.push(sel[i].typename);
                }
            }
            return '{' +
                '"open_documents":' + app.documents.length + ',' +
                '"active_doc":' + q(doc.name) + ',' +
                '"color_space":' + q(doc.documentColorSpace) + ',' +
                '"artboards":' + doc.artboards.length + ',' +
                '"artboard_w_pt":' + Math.round(ab[2] - ab[0]) + ',' +
                '"artboard_h_pt":' + Math.round(ab[1] - ab[3]) + ',' +
                '"active_layer":' + q(doc.activeLayer ? doc.activeLayer.name : "") + ',' +
                '"active_layer_locked":' + Boolean(doc.activeLayer && doc.activeLayer.locked) + ',' +
                '"layers_count":' + doc.layers.length + ',' +
                '"selection_count":' + (sel ? sel.length : 0) + ',' +
                '"selection_types":' + q(selTypes.join(",")) +
            '}';
        })();
        """
        raw = _run_jsx(jsx, launch_if_needed=False)
        if raw.lstrip().startswith("{"):
            try:
                info["telemetry"] = json.loads(raw)
            except Exception as e:
                info["telemetry_note"] = f"Parse notice: {e}"
        else:
            info["telemetry_note"] = raw
    elif running and not has_win and com_obj is None:
        info["telemetry_note"] = "Illustrator process detected in background without an active UI window yet."
    return json.dumps(info, ensure_ascii=False, indent=2)


def launch_illustrator() -> str:
    """Launch Adobe Illustrator on screen and wait briefly for workspace readiness."""
    has_win, win_title = _find_illustrator_window()
    if has_win:
        _focus_illustrator_window()
        return f"Adobe Illustrator is already open and focused ({win_title})."
    exe = _find_illustrator_exe()
    if exe and exe.exists():
        subprocess.Popen([str(exe)], stdout=subprocess.DEVNULL, stderr=subprocess.DEVNULL)
        for _ in range(18):
            time.sleep(1.0)
            ok, title = _find_illustrator_window()
            if ok:
                return f"Launched Adobe Illustrator: {title}"
        return f"Started launching Adobe Illustrator ({exe}); wait a moment for its workspace window to appear."
    return "Could not locate Adobe Illustrator installation."


def create_new_document(
    preset: Optional[str] = None,
    width: Optional[float] = None,
    height: Optional[float] = None,
    unit: str = "px",
    color_mode: Optional[str] = None,
    artboards: int = 1,
    title: Optional[str] = None,
) -> str:
    """Create a crisp new document/artboard inside Adobe Illustrator."""
    cfg = DOC_PRESETS.get(str(preset or "").lower().strip(), {})
    w = float(width if width is not None else cfg.get("width", 1920))
    h = float(height if height is not None else cfg.get("height", 1080))
    u = str(unit if width is not None else cfg.get("unit", unit or "px")).lower().strip()
    cmode = str(color_mode or cfg.get("color_mode", "RGB")).upper().strip()

    w_pt = _unit_to_pt(w, u)
    h_pt = _unit_to_pt(h, u)
    cs_enum = "DocumentColorSpace.CMYK" if cmode == "CMYK" else "DocumentColorSpace.RGB"
    ab_cnt = max(1, min(50, int(artboards or 1)))

    jsx = f"""
    (function() {{
        var preset = new DocumentPreset();
        preset.width = {w_pt:.2f};
        preset.height = {h_pt:.2f};
        preset.colorMode = {cs_enum};
        preset.numArtboards = {ab_cnt};
        {f'preset.title = {_esc_jsx(title)};' if title else ''}
        var doc = app.documents.addDocument(DocumentColorSpace.{"CMYK" if cmode == "CMYK" else "RGB"}, preset);
        app.executeMenuCommand("fitin");
        return "Created Illustrator document '" + doc.name + "' (" + {w_pt:.1f} + "x" + {h_pt:.1f} + " pt, {cmode}, {ab_cnt} artboard(s)).";
    }})();
    """
    return _run_jsx(jsx, launch_if_needed=True)


def draw_shape(
    shape: str = "rectangle",
    x: Optional[float] = None,
    y: Optional[float] = None,
    width: float = 240.0,
    height: float = 160.0,
    radius: float = 18.0,
    sides: int = 6,
    points: int = 5,
    fill_color: Any = "#38BDF8",
    stroke_color: Any = None,
    stroke_width: float = 2.0,
    opacity: float = 100.0,
    name: Optional[str] = None,
) -> str:
    """Draw a vector shape directly on the active Illustrator artboard."""
    shp = str(shape or "rectangle").lower().strip()
    w = float(width or 200)
    h = float(height or w)
    rad = float(radius or 18)
    s_cnt = max(3, int(sides or 6))
    p_cnt = max(3, int(points or 5))
    sw = float(stroke_width if stroke_width is not None else 0.0)
    op = max(0.0, min(100.0, float(opacity if opacity is not None else 100.0)))

    no_fill = str(fill_color or "").lower().strip() in ("none", "transparent")
    fr, fg, fb = _hex_to_rgb(fill_color)
    has_stroke = stroke_color is not None and str(stroke_color).lower().strip() not in ("", "none", "transparent")
    sr, sg, sb = _hex_to_rgb(stroke_color, (15, 23, 42))

    # Position relative to active artboard center if x/y not supplied
    x_expr = f"(ab[0] + {float(x):.2f})" if x is not None else f"(ab[0] + (abW - {w:.2f}) / 2)"
    y_expr = f"(ab[1] - {float(y):.2f})" if y is not None else f"(ab[1] - (abH - {h:.2f}) / 2)"

    if shp in ("ellipse", "circle", "oval"):
        create_js = f"var item = layer.pathItems.ellipse(topY, leftX, {w:.2f}, {h:.2f});"
    elif shp in ("rounded_rect", "rounded_rectangle", "round_rect"):
        create_js = f"var item = layer.pathItems.roundedRectangle(topY, leftX, {w:.2f}, {h:.2f}, {rad:.2f}, {rad:.2f});"
    elif shp in ("polygon", "hex", "triangle"):
        poly_sides = 3 if shp == "triangle" else s_cnt
        create_js = f"var item = layer.pathItems.polygon(leftX + {w/2:.2f}, topY - {h/2:.2f}, {min(w, h)/2:.2f}, {poly_sides});"
    elif shp == "star":
        r_out = min(w, h) / 2.0
        r_in = r_out * 0.45
        create_js = f"var item = layer.pathItems.star(leftX + {w/2:.2f}, topY - {h/2:.2f}, {r_out:.2f}, {r_in:.2f}, {p_cnt});"
    elif shp == "line":
        create_js = (
            f"var item = layer.pathItems.add();"
            f"item.setEntirePath([[leftX, topY], [leftX + {w:.2f}, topY - {h:.2f}]]);"
        )
        no_fill = True
        has_stroke = True
    else:
        create_js = f"var item = layer.pathItems.rectangle(topY, leftX, {w:.2f}, {h:.2f});"

    jsx = f"""
    (function() {{
        if (app.documents.length === 0) return "No active Illustrator document.";
        var doc = app.activeDocument;
        var layer = doc.activeLayer;
        var ab = doc.artboards[doc.artboards.getActiveArtboardIndex()].artboardRect;
        var abW = ab[2] - ab[0];
        var abH = ab[1] - ab[3];
        var leftX = {x_expr};
        var topY = {y_expr};
        {_jsx_color_helper()}
        {create_js}
        item.filled = {"false" if no_fill else "true"};
        {"" if no_fill else f"item.fillColor = makeCol({fr}, {fg}, {fb});"}
        item.stroked = {"true" if has_stroke else "false"};
        {"" if not has_stroke else f"item.strokeColor = makeCol({sr}, {sg}, {sb}); item.strokeWidth = {sw:.2f};"}
        item.opacity = {op:.1f};
        {f"item.name = {_esc_jsx(name)};" if name else ""}
        item.selected = true;
        app.redraw();
        return "Created {shp} shape on layer '" + layer.name + "'.";
    }})();
    """
    return _run_jsx(jsx)


def add_text(
    text: str,
    x: Optional[float] = None,
    y: Optional[float] = None,
    font_size: float = 48.0,
    font_name: Optional[str] = None,
    fill_color: Any = "#0F172A",
    align: str = "center",
) -> str:
    """Place crisp editable vector typography on the active Illustrator artboard."""
    if not text:
        return "Text content is required."
    fr, fg, fb = _hex_to_rgb(fill_color, (15, 23, 42))
    fs = max(4.0, float(font_size or 48.0))
    just_map = {
        "left": "Justification.LEFT",
        "center": "Justification.CENTER",
        "right": "Justification.RIGHT",
        "justify": "Justification.FULLJUSTIFYLASTLINELEFT",
    }
    just_js = just_map.get(str(align or "center").lower(), "Justification.CENTER")
    x_js = f"(ab[0] + {float(x):.2f})" if x is not None else "(ab[0] + abW / 2)"
    y_js = f"(ab[1] - {float(y):.2f})" if y is not None else "(ab[1] - abH / 2)"

    jsx = f"""
    (function() {{
        if (app.documents.length === 0) return "No active Illustrator document.";
        var doc = app.activeDocument;
        var ab = doc.artboards[doc.artboards.getActiveArtboardIndex()].artboardRect;
        var abW = ab[2] - ab[0];
        var abH = ab[1] - ab[3];
        var tf = doc.activeLayer.textFrames.add();
        tf.contents = {_esc_jsx(text)};
        tf.position = [{x_js}, {y_js}];
        var ca = tf.textRange.characterAttributes;
        ca.size = {fs:.1f};
        {_jsx_color_helper()}
        ca.fillColor = makeCol({fr}, {fg}, {fb});
        tf.textRange.paragraphAttributes.justification = {just_js};
        {f'try {{ ca.textFont = app.textFonts.getByName({_esc_jsx(font_name)}); }} catch(e) {{}}' if font_name else ''}
        if ({'true' if x is None else 'false'}) {{
            tf.left = ab[0] + (abW - tf.width) / 2;
        }}
        tf.selected = true;
        app.redraw();
        return "Placed text '" + tf.contents.slice(0, 40) + "' (" + {fs:.0f} + "pt).";
    }})();
    """
    return _run_jsx(jsx)


def style_selection(
    fill_color: Any = None,
    stroke_color: Any = None,
    stroke_width: Optional[float] = None,
    opacity: Optional[float] = None,
) -> str:
    """Update fill color, stroke color, stroke width, or opacity of selected objects."""
    fill_js = ""
    if fill_color is not None:
        if str(fill_color).lower().strip() in ("none", "transparent"):
            fill_js = (
                "if (it.typename === 'TextFrame') { it.textRange.characterAttributes.fillColor = new NoColor(); } "
                "else { it.filled = false; }"
            )
        else:
            r, g, b = _hex_to_rgb(fill_color)
            fill_js = (
                f"var _fc = makeCol({r}, {g}, {b}); "
                "if (it.typename === 'TextFrame') { it.textRange.characterAttributes.fillColor = _fc; } "
                "else { it.filled = true; it.fillColor = _fc; }"
            )

    stroke_js = ""
    if stroke_color is not None:
        if str(stroke_color).lower().strip() in ("none", "transparent"):
            stroke_js = (
                "if (it.typename === 'TextFrame') { it.textRange.characterAttributes.strokeColor = new NoColor(); } "
                "else { it.stroked = false; }"
            )
        else:
            r, g, b = _hex_to_rgb(stroke_color)
            stroke_js = (
                f"var _sc = makeCol({r}, {g}, {b}); "
                "if (it.typename === 'TextFrame') { it.textRange.characterAttributes.strokeColor = _sc; } "
                "else { it.stroked = true; it.strokeColor = _sc; }"
            )

    sw_js = ""
    if stroke_width is not None:
        sw_val = float(stroke_width)
        sw_js = (
            f"if (it.typename === 'TextFrame') {{ it.textRange.characterAttributes.strokeWeight = {sw_val:.2f}; }} "
            f"else {{ it.strokeWidth = {sw_val:.2f}; }}"
        )
    op_js = f"it.opacity = {max(0.0, min(100.0, float(opacity))):.1f};" if opacity is not None else ""

    jsx = f"""
    (function() {{
        if (app.documents.length === 0) return "No active Illustrator document.";
        var sel = app.activeDocument.selection;
        if (!sel || sel.length === 0) return "Nothing selected in Illustrator. Select an object first.";
        {_jsx_color_helper()}
        for (var i = 0; i < sel.length; i++) {{
            var it = sel[i];
            {fill_js}
            {stroke_js}
            {sw_js}
            {op_js}
        }}
        app.redraw();
        return "Styled " + sel.length + " selected object(s).";
    }})();
    """
    return _run_jsx(jsx)


def align_selection(alignment: str = "center") -> str:
    """Align selected object(s) precisely relative to the active artboard."""
    al = str(alignment or "center").lower().strip()
    pos_js = {
        "center":   "it.left = ab[0] + (abW - it.width)/2; it.top = ab[1] - (abH - it.height)/2;",
        "center_h": "it.left = ab[0] + (abW - it.width)/2;",
        "center_v": "it.top = ab[1] - (abH - it.height)/2;",
        "left":     "it.left = ab[0];",
        "right":    "it.left = ab[2] - it.width;",
        "top":      "it.top = ab[1];",
        "bottom":   "it.top = ab[3] + it.height;",
    }.get(al, "it.left = ab[0] + (abW - it.width)/2; it.top = ab[1] - (abH - it.height)/2;")

    jsx = f"""
    (function() {{
        if (app.documents.length === 0) return "No active Illustrator document.";
        var doc = app.activeDocument;
        var sel = doc.selection;
        if (!sel || sel.length === 0) return "Nothing selected to align.";
        var ab = doc.artboards[doc.artboards.getActiveArtboardIndex()].artboardRect;
        var abW = ab[2] - ab[0];
        var abH = ab[1] - ab[3];
        for (var i = 0; i < sel.length; i++) {{
            var it = sel[i];
            {pos_js}
        }}
        app.redraw();
        return "Aligned " + sel.length + " object(s) to artboard ({al}).";
    }})();
    """
    return _run_jsx(jsx)


def transform_selection(dx: float = 0.0, dy: float = 0.0, scale_x: float = 100.0, scale_y: float = 100.0, angle: float = 0.0) -> str:
    """Move, scale (percent), and/or rotate (degrees) selected Illustrator artwork."""
    jsx = f"""
    (function() {{
        if (app.documents.length === 0) return "No active Illustrator document.";
        var sel = app.activeDocument.selection;
        if (!sel || sel.length === 0) return "No objects selected to transform.";
        for (var i = 0; i < sel.length; i++) {{
            var it = sel[i];
            if ({float(dx):.2f} !== 0 || {float(dy):.2f} !== 0) it.translate({float(dx):.2f}, {-float(dy):.2f});
            if ({float(scale_x):.2f} !== 100 || {float(scale_y):.2f} !== 100) it.resize({float(scale_x):.2f}, {float(scale_y):.2f});
            if ({float(angle):.2f} !== 0) it.rotate({float(angle):.2f});
        }}
        app.redraw();
        return "Transformed " + sel.length + " selected object(s).";
    }})();
    """
    return _run_jsx(jsx)


def create_grid(rows: int = 2, cols: int = 3, gap_x: float = 20.0, gap_y: float = 20.0) -> str:
    """Duplicate the currently selected object/group into a clean rows x cols grid."""
    r = max(1, min(20, int(rows or 2)))
    c = max(1, min(20, int(cols or 3)))
    gx = float(gap_x or 20.0)
    gy = float(gap_y or 20.0)
    jsx = f"""
    (function() {{
        if (app.documents.length === 0) return "No active Illustrator document.";
        var sel = app.activeDocument.selection;
        if (!sel || sel.length === 0) return "Select an object first to create a grid.";
        var src = sel[0];
        var stepX = src.width + {gx:.2f};
        var stepY = src.height + {gy:.2f};
        var made = 0;
        for (var row = 0; row < {r}; row++) {{
            for (var col = 0; col < {c}; col++) {{
                if (row === 0 && col === 0) continue;
                var dup = src.duplicate();
                dup.translate(col * stepX, -row * stepY);
                made++;
            }}
        }}
        app.redraw();
        return "Generated " + {r} + "x" + {c} + " grid (" + made + " copies created).";
    }})();
    """
    return _run_jsx(jsx)


def execute_menu_command(command: str) -> str:
    """Execute a built-in Illustrator menu command (group, expand, pathfinder, clipping mask, outlines)."""
    raw = str(command or "").strip()
    mapped = ILLUSTRATOR_MENU_COMMANDS.get(raw.lower(), raw)
    jsx = f"""
    (function() {{
        app.executeMenuCommand({_esc_jsx(mapped)});
        app.redraw();
        return "Executed Illustrator command: " + {_esc_jsx(mapped)};
    }})();
    """
    return _run_jsx(jsx)


def export_artwork(format_name: str = "png", filename: Optional[str] = None, scale_percent: float = 200.0, transparent: bool = True) -> str:
    """Export active Illustrator artboard as PNG, SVG, PDF, JPG, or save as .ai."""
    fmt = str(format_name or "png").lower().strip().lstrip(".")
    ext = f".{fmt}" if fmt in ("png", "svg", "pdf", "jpg", "jpeg", "ai") else ".png"
    out_p = Path(filename).expanduser() if filename else (_DESKTOP / f"Nexa_Design_{int(time.time())}{ext}")
    if not out_p.is_absolute():
        out_p = _DESKTOP / out_p
    if out_p.suffix.lower() != ext:
        out_p = out_p.with_suffix(ext)
    out_p.parent.mkdir(parents=True, exist_ok=True)
    win_path = str(out_p).replace("\\", "/")

    if fmt == "png":
        sc = max(100.0, min(600.0, float(scale_percent or 200.0)))
        jsx = f"""
        (function() {{
            if (app.documents.length === 0) return "No active document to export.";
            var doc = app.activeDocument;
            var opt = new ExportOptionsPNG24();
            opt.artBoardClipping = true;
            opt.transparency = {"true" if transparent else "false"};
            opt.antiAliasing = true;
            opt.horizontalScale = {sc:.1f};
            opt.verticalScale = {sc:.1f};
            doc.exportFile(new File({_esc_jsx(win_path)}), ExportType.PNG24, opt);
            return "Exported PNG to " + {_esc_jsx(str(out_p))};
        }})();
        """
    elif fmt in ("jpg", "jpeg"):
        jsx = f"""
        (function() {{
            if (app.documents.length === 0) return "No active document to export.";
            var opt = new ExportOptionsJPEG();
            opt.artBoardClipping = true;
            opt.qualitySetting = 95;
            app.activeDocument.exportFile(new File({_esc_jsx(win_path)}), ExportType.JPEG, opt);
            return "Exported JPEG to " + {_esc_jsx(str(out_p))};
        }})();
        """
    elif fmt == "svg":
        jsx = f"""
        (function() {{
            if (app.documents.length === 0) return "No active document to export.";
            var opt = new ExportOptionsSVG();
            opt.embedRasterImages = true;
            app.activeDocument.exportFile(new File({_esc_jsx(win_path)}), ExportType.SVG, opt);
            return "Exported SVG to " + {_esc_jsx(str(out_p))};
        }})();
        """
    elif fmt == "pdf":
        jsx = f"""
        (function() {{
            if (app.documents.length === 0) return "No active document to save as PDF.";
            var opt = new PDFSaveOptions();
            opt.compatibility = PDFCompatibility.ACROBAT7;
            app.activeDocument.saveAs(new File({_esc_jsx(win_path)}), opt);
            return "Exported PDF to " + {_esc_jsx(str(out_p))};
        }})();
        """
    elif fmt == "ai":
        jsx = f"""
        (function() {{
            if (app.documents.length === 0) return "No active document to save.";
            var opt = new IllustratorSaveOptions();
            app.activeDocument.saveAs(new File({_esc_jsx(win_path)}), opt);
            return "Saved Illustrator file to " + {_esc_jsx(str(out_p))};
        }})();
        """
    else:
        return f"Unsupported export format '{fmt}'. Supported: png, jpg, svg, pdf, ai."

    return _run_jsx(jsx)


def guide_from_screen(query: str = "") -> str:
    """Capture live screen + Illustrator telemetry and provide expert step-by-step guidance."""
    user_q = str(query or "").strip() or "Look at Adobe Illustrator on my screen, explain what is happening, and give clear step-by-step guidance with exact shortcuts."
    telemetry = illustrator_status()

    try:
        from actions.screen_processor import _capture_screen, analyze_image_with_vision, is_last_capture_real
        img_bytes, mime_t = _capture_screen()
        if is_last_capture_real() and img_bytes:
            mentor_prompt = (
                "You are an expert Adobe Illustrator 2025 mentor helping the user on Windows.\n"
                f"Live Illustrator COM Telemetry:\n{telemetry}\n\n"
                f"User's Question / Difficulty: {user_q}\n\n"
                "Look carefully at the live screenshot (active tool on left toolbar, top/Properties panel, Layers panel, artboard, selection bounding box, or warning dialogs).\n"
                "Explain clearly in simple Bengali/English:\n"
                "1. What the current screen shows and why any issue is occurring.\n"
                "2. Exact step-by-step instructions and Windows shortcuts (`V`, `A`, `P`, `Shift+M`, `Ctrl+Shift+O`, etc.) to solve it.\n"
                "3. Keep it practical, warm, and crisp so they can follow right away."
            )
            return analyze_image_with_vision((img_bytes, mime_t), mentor_prompt)
    except Exception as e:
        print(f"[AdobeIllustrator] Vision coach fallback notice: {e}")

    # Offline cheat-sheet fallback if capture unavailable
    low = user_q.lower()
    matched = [v for k, v in TROUBLESHOOTING_TIPS.items() if any(tok in low for tok in k.split("_"))]
    tips_text = "\n".join(f"- {m}" for m in matched) if matched else "\n".join(f"- {v}" for v in TROUBLESHOOTING_TIPS.values())
    return f"Adobe Illustrator Status:\n{telemetry}\n\nHelpful Guide & Shortcuts:\n{tips_text}"


def list_shortcuts(topic: str = "") -> str:
    """Return quick Adobe Illustrator tool & action shortcuts for a given topic."""
    q = str(topic or "").lower().strip()
    items: List[str] = []
    for k, (key, desc) in TOOL_SHORTCUTS.items():
        if len(k) > 1 and (not q or q in k or q in desc.lower()):
            items.append(f"Tool '{k}': `{key.upper()}` — {desc}")
    for k, key in ACTION_SHORTCUTS.items():
        if not q or q in k:
            items.append(f"Action '{k}': `{key.upper()}`")
    for k, key in PANEL_SHORTCUTS.items():
        if not q or q in k:
            items.append(f"Panel '{k}': `{key.upper()}`")
    return "\n".join(items[:30]) if items else "\n".join(f"- {v}" for v in TROUBLESHOOTING_TIPS.values())


# ── Unified Tool Entrypoint ───────────────────────────────────────────────────

def adobe_illustrator(
    parameters: dict,
    response=None,
    player=None,
    session_memory=None,
) -> str:
    """Master dispatcher for Adobe Illustrator guidance, mouse/keyboard UI control, and JSX automation."""
    params = parameters or {}
    action = str(params.get("action", "guide")).lower().strip()

    if player:
        player.write_log(f"[Illustrator] action={action}")

    try:
        if action in ("guide", "help", "explain", "diagnose", "inspect"):
            return guide_from_screen(params.get("query") or params.get("text") or params.get("description") or "")

        if action in ("shortcuts", "cheat_sheet", "tips"):
            return list_shortcuts(params.get("query") or params.get("tool") or "")

        if action in ("status", "info", "check"):
            return illustrator_status()

        if action in ("launch", "open", "start"):
            return launch_illustrator()

        if action in ("new", "new_document", "create_document"):
            return create_new_document(
                preset=params.get("preset"),
                width=params.get("width"),
                height=params.get("height"),
                unit=params.get("unit", "px"),
                color_mode=params.get("color_mode"),
                artboards=int(params.get("artboards", 1)),
                title=params.get("title"),
            )

        if action in ("select_tool", "tool"):
            tool_name = str(params.get("tool") or params.get("name") or "selection").lower().strip()
            entry = TOOL_SHORTCUTS.get(tool_name)
            if not entry:
                return f"Unknown Illustrator tool '{tool_name}'. Available tools: {', '.join(k for k in TOOL_SHORTCUTS if len(k) > 1)}"
            _focus_illustrator_window()
            _send_hotkey_combo(entry[0])
            return f"Selected {entry[1]} (`{entry[0].upper()}`)."

        if action in ("shortcut", "hotkey", "action_key"):
            raw = str(params.get("keys") or params.get("command") or params.get("name") or "").lower().strip()
            combo = ACTION_SHORTCUTS.get(raw, raw)
            if not combo:
                return "Provide 'keys' or 'command' (e.g. 'group', 'clipping_mask', 'ctrl+shift+o')."
            _focus_illustrator_window()
            msg = _send_hotkey_combo(combo)
            return f"Illustrator shortcut executed: {msg} ({raw})."

        if action in ("panel", "toggle_panel"):
            p_name = str(params.get("panel") or params.get("name") or "layers").lower().strip()
            combo = PANEL_SHORTCUTS.get(p_name)
            if not combo:
                return f"No direct shortcut for '{p_name}'. Try action='ui_click' with description='Window menu -> {p_name}'."
            _focus_illustrator_window()
            msg = _send_hotkey_combo(combo)
            return f"Toggled Illustrator '{p_name}' panel ({msg})."

        if action in ("ui_click", "screen_click"):
            desc = str(params.get("description") or params.get("target") or "").strip()
            if not desc:
                return "Provide 'description' of the Illustrator UI button/panel/menu to click."
            _focus_illustrator_window()
            from actions.computer_control import computer_control
            return computer_control({"action": "screen_click", "description": f"In Adobe Illustrator: {desc}"})

        if action == "canvas_click":
            import pyautogui
            _focus_illustrator_window()
            x = int(params.get("x", 0))
            y = int(params.get("y", 0))
            if bool(params.get("double", False)):
                pyautogui.doubleClick(x, y)
                return f"Double-clicked Illustrator canvas at ({x}, {y})."
            pyautogui.click(x, y, button=str(params.get("button", "left")).lower())
            return f"Clicked Illustrator canvas at ({x}, {y})."

        if action == "canvas_drag":
            import pyautogui
            _focus_illustrator_window()
            x1, y1 = int(params.get("x1", 0)), int(params.get("y1", 0))
            x2, y2 = int(params.get("x2", 0)), int(params.get("y2", 0))
            hold_shift = bool(params.get("hold_shift", False))
            hold_alt = bool(params.get("hold_alt", False))
            if hold_shift:
                pyautogui.keyDown("shift")
            if hold_alt:
                pyautogui.keyDown("alt")
            try:
                pyautogui.moveTo(x1, y1, duration=0.12)
                pyautogui.mouseDown(button=str(params.get("button", "left")).lower())
                pyautogui.moveTo(x2, y2, duration=0.25)
                pyautogui.mouseUp(button=str(params.get("button", "left")).lower())
            finally:
                if hold_alt:
                    pyautogui.keyUp("alt")
                if hold_shift:
                    pyautogui.keyUp("shift")
            return f"Dragged on Illustrator canvas from ({x1},{y1}) to ({x2},{y2})."

        if action in ("draw_shape", "shape", "draw"):
            return draw_shape(
                shape=params.get("shape", "rectangle"),
                x=params.get("x"),
                y=params.get("y"),
                width=params.get("width", 240.0),
                height=params.get("height", 160.0),
                radius=params.get("radius", 18.0),
                sides=params.get("sides", 6),
                points=params.get("points", 5),
                fill_color=params.get("fill_color", "#38BDF8"),
                stroke_color=params.get("stroke_color"),
                stroke_width=params.get("stroke_width", 2.0),
                opacity=params.get("opacity", 100.0),
                name=params.get("name"),
            )

        if action in ("add_text", "text"):
            return add_text(
                text=params.get("text") or params.get("content") or "",
                x=params.get("x"),
                y=params.get("y"),
                font_size=params.get("font_size", 48.0),
                font_name=params.get("font_name"),
                fill_color=params.get("fill_color", "#0F172A"),
                align=params.get("align", "center"),
            )

        if action in ("style", "style_selection", "color"):
            return style_selection(
                fill_color=params.get("fill_color"),
                stroke_color=params.get("stroke_color"),
                stroke_width=params.get("stroke_width"),
                opacity=params.get("opacity"),
            )

        if action in ("align", "align_selection", "align_to_artboard"):
            return align_selection(params.get("alignment") or params.get("align") or "center")

        if action in ("transform", "transform_selection", "move", "scale", "rotate"):
            return transform_selection(
                dx=float(params.get("dx", 0.0)),
                dy=float(params.get("dy", 0.0)),
                scale_x=float(params.get("scale_x", 100.0)),
                scale_y=float(params.get("scale_y", 100.0)),
                angle=float(params.get("angle", 0.0)),
            )

        if action in ("grid", "create_grid"):
            return create_grid(
                rows=int(params.get("rows", 2)),
                cols=int(params.get("cols", 3)),
                gap_x=float(params.get("gap_x", 20.0)),
                gap_y=float(params.get("gap_y", 20.0)),
            )

        if action in ("menu", "execute_menu", "pathfinder", "group", "ungroup", "clipping_mask", "outline_text", "expand"):
            cmd = params.get("command") or (action if action not in ("menu", "execute_menu", "pathfinder") else "unite")
            return execute_menu_command(cmd)

        if action in ("export", "save_export"):
            return export_artwork(
                format_name=params.get("format", "png"),
                filename=params.get("filename") or params.get("output_path"),
                scale_percent=float(params.get("scale_percent", 200.0)),
                transparent=bool(params.get("transparent", True)),
            )

        if action in ("run_jsx", "jsx", "script"):
            code = params.get("jsx_code") or params.get("code") or ""
            if not code.strip():
                return "ExtendScript 'jsx_code' is required."
            return _run_jsx(code)

        return f"Unknown Adobe Illustrator action '{action}'."
    except Exception as e:
        return f"Adobe Illustrator Error: {e}"


TOOL = {
    "name": "adobe_illustrator",
    "description": (
        "Master Adobe Illustrator AI Coach & Automation Tool: "
        "1. Live Screen Guidance (`action='guide'`): Captures screen + reads Illustrator COM state to explain steps, fix mistakes, and give shortcuts. "
        "2. Mouse & Keyboard Control (`select_tool`, `shortcut`, `panel`, `ui_click`, `canvas_drag`, `canvas_click`): Focuses Illustrator and executes 40+ tools, panels, shortcuts, vision UI clicks, or Shift/Alt canvas drags. "
        "3. Exact Vector Automation via ExtendScript COM (`launch`, `status`, `new_document`, `draw_shape`, `add_text`, `style_selection`, `align`, `transform`, `create_grid`, `pathfinder`, `clipping_mask`, `outline_text`, `expand`, `export`, `run_jsx`)."
    ),
    "risk_level": "R1_REVERSIBLE",
    "requires_confirmation": False,
    "undo_supported": True,
    "parameters": {
        "type": "OBJECT",
        "properties": {
            "action": {
                "type": "STRING",
                "description": (
                    "guide | shortcuts | status | launch | new_document | select_tool | shortcut | panel | "
                    "ui_click | canvas_click | canvas_drag | draw_shape | add_text | style_selection | "
                    "align | transform | create_grid | execute_menu | pathfinder | group | ungroup | "
                    "clipping_mask | outline_text | expand | export | run_jsx"
                ),
            },
            "query": {"type": "STRING", "description": "User question or difficulty in Illustrator for action='guide' or 'shortcuts'"},
            "tool": {"type": "STRING", "description": "Illustrator tool e.g. selection, direct_selection, pen, curvature, type, rectangle, ellipse, shape_builder, width, gradient, eyedropper, artboard"},
            "keys": {"type": "STRING", "description": "Shortcut string e.g. 'ctrl+shift+o', or action command like 'group', 'clipping_mask', 'smart_guides'"},
            "panel": {"type": "STRING", "description": "Panel name e.g. layers, pathfinder, align, appearance, properties, gradient, stroke, swatches"},
            "description": {"type": "STRING", "description": "Visual description of Illustrator button/menu/panel for ui_click"},
            "preset": {"type": "STRING", "description": "Document preset: a4 | letter | legal | business_card | square_1080 | instagram_post | youtube_thumbnail | logo_1000 | banner | poster_a3"},
            "width": {"type": "NUMBER", "description": "Shape or document width"},
            "height": {"type": "NUMBER", "description": "Shape or document height"},
            "unit": {"type": "STRING", "description": "px | pt | mm | cm | in"},
            "color_mode": {"type": "STRING", "description": "RGB | CMYK"},
            "artboards": {"type": "INTEGER", "description": "Number of artboards"},
            "shape": {"type": "STRING", "description": "rectangle | rounded_rect | ellipse | circle | polygon | triangle | star | line"},
            "x": {"type": "NUMBER", "description": "Canvas or artboard X coordinate"},
            "y": {"type": "NUMBER", "description": "Canvas or artboard Y coordinate"},
            "x1": {"type": "INTEGER", "description": "Drag start screen X"},
            "y1": {"type": "INTEGER", "description": "Drag start screen Y"},
            "x2": {"type": "INTEGER", "description": "Drag end screen X"},
            "y2": {"type": "INTEGER", "description": "Drag end screen Y"},
            "hold_shift": {"type": "BOOLEAN", "description": "Hold Shift while dragging (square/circle/straight line)"},
            "hold_alt": {"type": "BOOLEAN", "description": "Hold Alt while dragging (center draw/duplicate)"},
            "text": {"type": "STRING", "description": "Text string for add_text"},
            "font_name": {"type": "STRING", "description": "PostScript/system font name"},
            "font_size": {"type": "NUMBER", "description": "Font size in points"},
            "fill_color": {"type": "STRING", "description": "Hex color e.g. '#38BDF8', named color, or 'none'"},
            "stroke_color": {"type": "STRING", "description": "Hex stroke color or 'none'"},
            "stroke_width": {"type": "NUMBER", "description": "Stroke width in points"},
            "opacity": {"type": "NUMBER", "description": "Opacity 0-100"},
            "alignment": {"type": "STRING", "description": "center | center_h | center_v | left | right | top | bottom"},
            "dx": {"type": "NUMBER", "description": "Move delta X (pt)"},
            "dy": {"type": "NUMBER", "description": "Move delta Y (pt)"},
            "scale_x": {"type": "NUMBER", "description": "Scale width % (default 100)"},
            "scale_y": {"type": "NUMBER", "description": "Scale height % (default 100)"},
            "angle": {"type": "NUMBER", "description": "Rotation angle in degrees"},
            "rows": {"type": "INTEGER", "description": "Grid rows"},
            "cols": {"type": "INTEGER", "description": "Grid columns"},
            "command": {"type": "STRING", "description": "Menu command e.g. unite, minus_front, intersect, exclude, divide, expand, group"},
            "format": {"type": "STRING", "description": "Export format: png | jpg | svg | pdf | ai"},
            "filename": {"type": "STRING", "description": "Output filename/path"},
            "jsx_code": {"type": "STRING", "description": "Custom ExtendScript JavaScript to run inside Adobe Illustrator"},
        },
        "required": ["action"],
    },
    "handler": adobe_illustrator,
}
