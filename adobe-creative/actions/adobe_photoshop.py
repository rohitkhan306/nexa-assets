"""
adobe_photoshop.py — Master Adobe Photoshop Live AI Coach & Full Automation Engine
===================================================================================
Provides 100% end-to-end control and live screen coaching for Adobe Photoshop:
1. Live Screen Mentor (`guide`, `shortcuts`, `status`): Captures live screen + reads real-time
   Photoshop telemetry (open doc, dimensions/DPI, color mode, active layer/lock/mask, selection),
   diagnoses why tools behave unexpectedly, and explains clear steps & shortcuts in Bengali/English.
2. Hands-On Mouse & Keyboard Control (`select_tool`, `shortcut`, `panel`, `ui_click`, `canvas_click`,
   `canvas_drag`): Focuses Photoshop and executes 35+ tools, commands, panels, vision UI clicks,
   and Shift/Alt canvas drags.
3. Precision Automation via Windows COM + CLI ExtendScript (`DoJavaScript`, pure ES3):
   - `launch`, `status`, `new_document` (YouTube/Instagram/Passport/Print/Custom RGB & CMYK)
   - `open_file`, `place_image`, `manage_layer` (unlock, new, duplicate, blend mode, opacity, mask, flatten)
   - `draw_shape` / `fill_canvas`, `add_text` (with Drop Shadow & Stroke layer styles)
   - `adjust_image` (Brightness/Contrast, Hue/Saturation, Auto Levels/Contrast, Sharpen, Gaussian Blur)
   - `select_and_mask` (`select_subject`, AI `remove_background` via Layer Mask, invert, feather)
   - `resize_crop` (resize image/canvas, rotate, flip), `batch_process` folder, `export` (PNG/JPG/PSD/PDF/WEBP), `run_jsx`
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


# ── Photoshop Tool Shortcuts, Command Shortcuts & Presets ─────────────────────

PS_TOOL_SHORTCUTS: Dict[str, Tuple[str, str]] = {
    "move":             ("v",       "Move Tool (লেয়ার/অবজেক্ট সরানো)"),
    "v":                ("v",       "Move Tool"),
    "marquee":          ("m",       "Rectangular/Elliptical Marquee Tool (সিলেকশন)"),
    "m":                ("m",       "Marquee Tool"),
    "lasso":            ("l",       "Lasso / Polygonal / Magnetic Lasso Tool"),
    "l":                ("l",       "Lasso Tool"),
    "quick_selection":  ("w",       "Object Selection / Quick Selection / Magic Wand Tool"),
    "magic_wand":       ("w",       "Magic Wand / Quick Selection Tool"),
    "w":                ("w",       "Quick Selection Tool"),
    "crop":             ("c",       "Crop Tool (ছবি কাটা ও রিসাইজ)"),
    "c":                ("c",       "Crop Tool"),
    "eyedropper":       ("i",       "Eyedropper Tool (রঙ পিক করা)"),
    "spot_healing":     ("j",       "Spot Healing Brush / Patch Tool (দাগ মুছা)"),
    "healing":          ("j",       "Spot Healing Brush Tool"),
    "j":                ("j",       "Spot Healing Tool"),
    "brush":            ("b",       "Brush Tool (পেইন্ট ও মাস্ক এডিট)"),
    "b":                ("b",       "Brush Tool"),
    "clone_stamp":      ("s",       "Clone Stamp Tool (অংশ কপি করে রিটাচ)"),
    "s":                ("s",       "Clone Stamp Tool"),
    "history_brush":    ("y",       "History Brush Tool"),
    "eraser":           ("e",       "Eraser Tool"),
    "gradient":         ("g",       "Gradient / Paint Bucket Tool"),
    "g":                ("g",       "Gradient Tool"),
    "dodge":            ("o",       "Dodge / Burn / Sponge Tool (আলো-ছায়া বাড়ানো/কমানো)"),
    "pen":              ("p",       "Pen Tool (নিখুঁত ক্লিপিং পাথ)"),
    "p":                ("p",       "Pen Tool"),
    "type":             ("t",       "Horizontal Type Tool (টেক্সট লেখা)"),
    "text":             ("t",       "Type Tool"),
    "t":                ("t",       "Type Tool"),
    "path_selection":   ("a",       "Path / Direct Selection Tool"),
    "shape":            ("u",       "Rectangle / Rounded / Ellipse Shape Tool"),
    "u":                ("u",       "Shape Tool"),
    "hand":             ("h",       "Hand Tool (ক্যানভাস প্যান করা)"),
    "zoom":             ("z",       "Zoom Tool"),
    "default_colors":   ("d",       "Reset Foreground Black & Background White"),
    "swap_colors":      ("x",       "Swap Foreground/Background Color (মাস্কিংয়ে দারুণ কার্যকর)"),
    "quick_mask":       ("q",       "Toggle Quick Mask Mode"),
}

PS_ACTION_SHORTCUTS: Dict[str, str] = {
    "undo":                 "ctrl+z",
    "step_backward":        "ctrl+alt+z",
    "redo":                 "ctrl+shift+z",
    "copy":                 "ctrl+c",
    "cut":                  "ctrl+x",
    "paste":                "ctrl+v",
    "select_all":           "ctrl+a",
    "deselect":             "ctrl+d",
    "reselect":             "ctrl+shift+d",
    "invert_selection":     "ctrl+shift+i",
    "free_transform":       "ctrl+t",
    "duplicate_layer":      "ctrl+j",
    "new_layer":            "ctrl+shift+n",
    "group":                "ctrl+g",
    "ungroup":              "ctrl+shift+g",
    "merge_layers":         "ctrl+e",
    "stamp_visible":        "ctrl+alt+shift+e",
    "clipping_mask":        "ctrl+alt+g",
    "levels":               "ctrl+l",
    "curves":               "ctrl+m",
    "hue_saturation":       "ctrl+u",
    "desaturate":           "ctrl+shift+u",
    "invert":               "ctrl+i",
    "fill_dialog":          "shift+f5",
    "content_aware_scale":  "ctrl+alt+shift+c",
    "commit_text":          "ctrl+enter",
    "zoom_in":              "ctrl+=",
    "zoom_out":             "ctrl+-",
    "fit_screen":           "ctrl+0",
    "actual_pixels":        "ctrl+1",
    "rulers":               "ctrl+r",
    "guides":               "ctrl+;",
    "save":                 "ctrl+s",
    "save_as":              "ctrl+shift+s",
    "export_as":            "ctrl+alt+shift+w",
    "export_web":           "ctrl+alt+shift+s",
}

PS_PANEL_SHORTCUTS: Dict[str, str] = {
    "layers":       "f7",
    "brushes":      "f5",
    "color":        "f6",
    "info":         "f8",
    "actions":      "alt+f9",
}

PS_DOC_PRESETS: Dict[str, Dict[str, Any]] = {
    "youtube_thumbnail": {"width": 1280, "height": 720,  "resolution": 72,  "color_mode": "RGB"},
    "instagram_post":    {"width": 1080, "height": 1080, "resolution": 72,  "color_mode": "RGB"},
    "instagram_story":   {"width": 1080, "height": 1920, "resolution": 72,  "color_mode": "RGB"},
    "square_1080":       {"width": 1080, "height": 1080, "resolution": 72,  "color_mode": "RGB"},
    "facebook_cover":    {"width": 1640, "height": 924,  "resolution": 72,  "color_mode": "RGB"},
    "banner_web":        {"width": 1920, "height": 1080, "resolution": 72,  "color_mode": "RGB"},
    "logo_1000":         {"width": 1000, "height": 1000, "resolution": 300, "color_mode": "RGB"},
    "passport_photo":    {"width": 1200, "height": 1500, "resolution": 300, "color_mode": "RGB"},
    "a4_print":          {"width": 2480, "height": 3508, "resolution": 300, "color_mode": "CMYK"},
    "business_card":     {"width": 1050, "height": 600,  "resolution": 300, "color_mode": "CMYK"},
}

PS_TROUBLESHOOTING_TIPS: Dict[str, str] = {
    "locked_background": "Background লেয়ার লক থাকলে ট্রান্সপারেন্ট ইরেজ বা মুভ করা যায় না — Layers প্যানেলে (`F7`) তালা আইকনে ক্লিক করুন বা `unlock_background` ব্যবহার করুন।",
    "brush_not_working": "Brush (`B`) কাজ না করলে চেক করুন: ১) লেয়ার লক কি না, ২) Opacity/Flow ০% কি না, ৩) ভুল করে কোনো ছোট সিলেকশন (`Ctrl+D` দিয়ে Deselect করুন) বা Adjustment Layer সিলেক্ট আছে কি না, ৪) Blend Mode Normal কি না।",
    "cursor_crosshair":  "Brush বা Tool-এর গোল সাইজ না দেখিয়ে শুধু `+` ক্রসহেয়ার দেখালে কিবোর্ডের **Caps Lock** বন্ধ করুন!",
    "mask_colors":       "Layer Mask-এ **সাদা (`#FFFFFF`)** পেইন্ট করলে ছবি দৃশ্যমান হয় আর **কালো (`#000000`)** পেইন্ট করলে মুছে যায় (`D` চাপলে ডিফল্ট, `X` চাপলে সাদা-কালো অদলবদল হয়)।",
    "type_stuck":        "Type Tool (`T`) দিয়ে লেখা শেষ করার পর শর্টকাট কাজ না করলে **`Ctrl+Enter`** চেপে টেক্সট কমিট করে Move Tool (`V`)-এ আসুন।",
    "transform_disabled":"`Ctrl+T` (Free Transform) কাজ না করলে দেখুন Empty Layer বা Locked Background Layer সিলেক্ট করা আছে কি না।",
}


# ── Process, Window & Hybrid COM / CLI ExtendScript Helpers ──────────────────

def _find_photoshop_exe() -> Optional[Path]:
    if not _IS_WIN:
        return None
    which_p = shutil.which("Photoshop.exe")
    if which_p:
        return Path(which_p)
    adobe_dir = Path(r"C:\Program Files\Adobe")
    if adobe_dir.exists():
        dirs = sorted(adobe_dir.glob("Adobe Photoshop*"), reverse=True)
        for d in dirs:
            exe = d / "Photoshop.exe"
            if exe.exists():
                return exe
    return None


def _get_photoshop_pids() -> set[int]:
    pids: set[int] = set()
    try:
        import psutil
        for proc in psutil.process_iter(["pid", "name"]):
            pname = (proc.info.get("name") or "").lower().strip()
            if pname in ("photoshop.exe", "adobe photoshop"):
                pids.add(int(proc.info["pid"]))
    except Exception:
        pass
    return pids


def _is_photoshop_running() -> bool:
    return bool(_get_photoshop_pids())


def _find_photoshop_window() -> Tuple[bool, str]:
    """Return (has_visible_window, title) strictly owned by running Photoshop.exe PID."""
    if not _IS_WIN:
        return (False, "")
    ps_pids = _get_photoshop_pids()
    if not ps_pids:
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
            if int(pid.value) in ps_pids:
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


def _get_photoshop_com(launch_if_needed: bool = False):
    if not _IS_WIN:
        return None
    import win32com.client
    if _is_photoshop_running():
        for progid in ("Photoshop.Application", "Photoshop.Application.160"):
            try:
                return win32com.client.GetActiveObject(progid)
            except Exception:
                pass
        if not launch_if_needed:
            return None
    if launch_if_needed:
        exe = _find_photoshop_exe()
        if exe and exe.exists() and not _find_photoshop_window()[0]:
            subprocess.Popen([str(exe)], stdout=subprocess.DEVNULL, stderr=subprocess.DEVNULL)
            for _ in range(20):
                time.sleep(1.0)
                if _find_photoshop_window()[0]:
                    for progid in ("Photoshop.Application",):
                        try:
                            return win32com.client.GetActiveObject(progid)
                        except Exception:
                            pass
                    break
        try:
            return win32com.client.GetActiveObject("Photoshop.Application")
        except Exception:
            pass
    return None


def _run_jsx_via_cli(jsx_code: str, exe: Path, timeout: float = 12.0) -> Optional[str]:
    """IPC fallback: pass a temporary wrapper .jsx directly to Photoshop.exe."""
    tmp_dir = Path(tempfile.gettempdir())
    token = uuid.uuid4().hex[:10]
    jsx_path = tmp_dir / f"nexa_ps_{token}.jsx"
    out_path = tmp_dir / f"nexa_ps_{token}_out.txt"
    win_out = str(out_path).replace("\\", "/")
    wrapper = (
        f"var _outFile = new File({_esc_jsx(win_out)});\n"
        f"try {{\n"
        f"    var _r = eval({json.dumps(jsx_code)});\n"
        f"    _outFile.encoding = 'UTF-8';\n"
        f"    _outFile.open('w');\n"
        f"    _outFile.write(_r !== undefined && _r !== null ? String(_r) : 'Photoshop script executed.');\n"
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
        return f"Photoshop CLI JSX fallback error: {e}"
    finally:
        for p in (jsx_path, out_path):
            try:
                if p.exists():
                    p.unlink()
            except Exception:
                pass


def _focus_photoshop_window() -> bool:
    try:
        from actions.computer_control import _focus_window
        for target in ("Adobe Photoshop", "Photoshop"):
            res = _focus_window(target)
            if "Focused" in str(res) or "Activated" in str(res):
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


def _esc_jsx(text: str) -> str:
    return json.dumps(str(text or ""))


def _jsx_solid_color_helper() -> str:
    """Shared ES3 SolidColor helper setting exact RGBColor (safe across Photoshop docs)."""
    return """
        function makePsCol(r, g, b) {
            var c = new SolidColor();
            c.rgb.red = r;
            c.rgb.green = g;
            c.rgb.blue = b;
            return c;
        }
    """


def _run_jsx(jsx_code: str, launch_if_needed: bool = False) -> str:
    if not _IS_WIN:
        return "Adobe Photoshop COM automation is supported on Windows."
    app = _get_photoshop_com(launch_if_needed=launch_if_needed)
    if app is not None:
        try:
            res = app.DoJavaScript(jsx_code)
            return str(res) if res is not None else "Photoshop ExtendScript executed successfully."
        except Exception as e:
            return f"ExtendScript execution error: {e}"

    exe = _find_photoshop_exe()
    has_win, _ = _find_photoshop_window()
    if exe and exe.exists() and (has_win or launch_if_needed):
        cli_res = _run_jsx_via_cli(jsx_code, exe, timeout=20.0 if launch_if_needed else 10.0)
        if cli_res is not None:
            return cli_res

    return "Adobe Photoshop active window/COM is not ready yet. Call action='launch' or open Photoshop first."


# ── Core Operations ───────────────────────────────────────────────────────────

def photoshop_status() -> str:
    """Return live Adobe Photoshop installation, process, window, COM & active document telemetry."""
    exe = _find_photoshop_exe()
    running = _is_photoshop_running()
    has_win, win_title = _find_photoshop_window()
    com_obj = _get_photoshop_com(launch_if_needed=False) if running else None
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
            var al = doc.activeLayer;
            var hasSel = false;
            try { var b = doc.selection.bounds; hasSel = Boolean(b); } catch (e) { hasSel = false; }
            return '{' +
                '"open_documents":' + app.documents.length + ',' +
                '"active_doc":' + q(doc.name) + ',' +
                '"width_px":' + Math.round(doc.width.as("px")) + ',' +
                '"height_px":' + Math.round(doc.height.as("px")) + ',' +
                '"resolution_dpi":' + Math.round(doc.resolution) + ',' +
                '"color_mode":' + q(doc.mode) + ',' +
                '"layers_count":' + doc.layers.length + ',' +
                '"active_layer":' + q(al ? al.name : "") + ',' +
                '"active_layer_kind":' + q(al ? String(al.kind) : "") + ',' +
                '"active_layer_locked":' + Boolean(al && (al.allLocked || al.pixelsLocked || al.positionLocked)) + ',' +
                '"is_background_layer":' + Boolean(al && al.isBackgroundLayer) + ',' +
                '"has_selection":' + hasSel +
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
        info["telemetry_note"] = "Photoshop process detected in background without an active UI window yet."
    return json.dumps(info, ensure_ascii=False, indent=2)


def launch_photoshop() -> str:
    """Launch Adobe Photoshop on screen and focus its workspace."""
    has_win, win_title = _find_photoshop_window()
    if has_win:
        _focus_photoshop_window()
        return f"Adobe Photoshop is already open and focused ({win_title})."
    exe = _find_photoshop_exe()
    if exe and exe.exists():
        subprocess.Popen([str(exe)], stdout=subprocess.DEVNULL, stderr=subprocess.DEVNULL)
        for _ in range(20):
            time.sleep(1.0)
            ok, title = _find_photoshop_window()
            if ok:
                return f"Launched Adobe Photoshop: {title}"
        return f"Started launching Adobe Photoshop ({exe}); wait a moment for workspace readiness."
    return "Could not locate Adobe Photoshop executable."


def create_new_document(
    preset: Optional[str] = None,
    width: Optional[float] = None,
    height: Optional[float] = None,
    resolution: float = 72.0,
    color_mode: Optional[str] = None,
    fill_background: str = "transparent",
    title: Optional[str] = None,
) -> str:
    """Create a new Adobe Photoshop canvas using preset or custom pixel dimensions."""
    cfg = PS_DOC_PRESETS.get(str(preset or "").lower().strip(), {})
    w = int(width if width is not None else cfg.get("width", 1920))
    h = int(height if height is not None else cfg.get("height", 1080))
    dpi = float(cfg.get("resolution", resolution or 72.0))
    cmode = str(color_mode or cfg.get("color_mode", "RGB")).upper().strip()
    mode_js = "NewDocumentMode.CMYK" if cmode == "CMYK" else "NewDocumentMode.RGB"
    bg_map = {
        "white": "DocumentFill.WHITE",
        "background": "DocumentFill.BACKGROUNDCOLOR",
        "transparent": "DocumentFill.TRANSPARENT",
    }
    fill_js = bg_map.get(str(fill_background or "transparent").lower().strip(), "DocumentFill.TRANSPARENT")
    doc_name = _esc_jsx(title or f"Nexa_{preset or 'Canvas'}")

    jsx = f"""
    (function() {{
        var prevUnits = app.preferences.rulerUnits;
        app.preferences.rulerUnits = Units.PIXELS;
        var doc = app.documents.add({w}, {h}, {dpi:.1f}, {doc_name}, {mode_js}, {fill_js});
        app.preferences.rulerUnits = prevUnits;
        return "Created Photoshop canvas '" + doc.name + "' (" + {w} + "x" + {h} + " px, " + {dpi:.0f} + " DPI, {cmode}).";
    }})();
    """
    return _run_jsx(jsx, launch_if_needed=True)


def open_or_place_image(file_path: str, place_as_layer: bool = False) -> str:
    """Open an image file in Photoshop or place it as a layer inside the active document."""
    if not file_path:
        return "Provide 'file_path' to open or place in Photoshop."
    p = Path(file_path).expanduser().resolve()
    if not p.exists():
        return f"Image file not found: {p}"
    win_p = str(p).replace("\\", "/")

    if place_as_layer:
        jsx = f"""
        (function() {{
            if (app.documents.length === 0) {{
                app.open(new File({_esc_jsx(win_p)}));
                return "Opened '" + app.activeDocument.name + "' in Photoshop.";
            }}
            var idPlc = charIDToTypeID("Plc ");
            var desc = new ActionDescriptor();
            desc.putPath(charIDToTypeID("null"), new File({_esc_jsx(win_p)}));
            desc.putEnumerated(charIDToTypeID("FTcs"), charIDToTypeID("QCSt"), charIDToTypeID("Qcsa"));
            executeAction(idPlc, desc, DialogModes.NO);
            return "Placed image '" + {_esc_jsx(p.name)} + "' as Smart Object layer in active canvas.";
        }})();
        """
    else:
        jsx = f"""
        (function() {{
            var doc = app.open(new File({_esc_jsx(win_p)}));
            return "Opened '" + doc.name + "' (" + Math.round(doc.width.as('px')) + "x" + Math.round(doc.height.as('px')) + " px).";
        }})();
        """
    return _run_jsx(jsx, launch_if_needed=True)


def manage_layer(
    operation: str = "new_layer",
    layer_name: Optional[str] = None,
    opacity: Optional[float] = None,
    blend_mode: Optional[str] = None,
) -> str:
    """Create, unlock Background, duplicate, rename, delete, mask, style blend/opacity, merge, or flatten layers."""
    op = str(operation or "new_layer").lower().strip()
    blend_map = {
        "normal": "BlendMode.NORMAL",
        "multiply": "BlendMode.MULTIPLY",
        "screen": "BlendMode.SCREEN",
        "overlay": "BlendMode.OVERLAY",
        "soft_light": "BlendMode.SOFTLIGHT",
        "hard_light": "BlendMode.HARDLIGHT",
        "color_dodge": "BlendMode.COLORDODGE",
        "darken": "BlendMode.DARKEN",
        "lighten": "BlendMode.LIGHTEN",
    }

    if op == "unlock_background":
        op_js = (
            "if (al.isBackgroundLayer) { al.isBackgroundLayer = false; }"
            f"{f' al.name = {_esc_jsx(layer_name)};' if layer_name else ''}"
            "return 'Unlocked Background layer -> ' + al.name;"
        )
    elif op in ("new", "new_layer"):
        op_js = (
            "var nl = doc.artLayers.add();"
            f"{f'nl.name = {_esc_jsx(layer_name)};' if layer_name else ''}"
            "return 'Created layer: ' + nl.name;"
        )
    elif op == "duplicate":
        op_js = (
            "var dup = al.duplicate();"
            f"{f'dup.name = {_esc_jsx(layer_name)};' if layer_name else ''}"
            "return 'Duplicated layer -> ' + dup.name;"
        )
    elif op == "rename" and layer_name:
        op_js = f"al.name = {_esc_jsx(layer_name)}; return 'Renamed layer to ' + al.name;"
    elif op == "delete":
        op_js = "var nm = al.name; al.remove(); return 'Deleted layer ' + nm;"
    elif op in ("clipping_mask", "clip"):
        op_js = "al.grouped = true; return 'Applied clipping mask to ' + al.name;"
    elif op == "release_clipping_mask":
        op_js = "al.grouped = false; return 'Released clipping mask on ' + al.name;"
    elif op in ("add_mask", "layer_mask"):
        op_js = (
            "var idMk = charIDToTypeID('Mk  '); var d = new ActionDescriptor();"
            "d.putClass(charIDToTypeID('Nw  '), charIDToTypeID('Chnl'));"
            "var r = new ActionReference(); r.putEnumerated(charIDToTypeID('Chnl'), charIDToTypeID('Chnl'), charIDToTypeID('Msk '));"
            "d.putReference(charIDToTypeID('At  '), r);"
            "d.putEnumerated(charIDToTypeID('Usng'), charIDToTypeID('UsrM'), charIDToTypeID('RvlA'));"
            "executeAction(idMk, d, DialogModes.NO); return 'Added Layer Mask to ' + al.name;"
        )
    elif op in ("merge", "merge_down"):
        op_js = "doc.activeLayer.merge(); return 'Merged layer down.';"
    elif op == "flatten":
        op_js = "doc.flatten(); return 'Flattened all layers.';"
    elif op == "rasterize":
        op_js = "al.rasterize(RasterizeType.ENTIRELAYER); return 'Rasterized layer ' + al.name;"
    else:
        op_js = "return 'Updated layer properties for ' + al.name;"

    extra_js = ""
    if opacity is not None:
        extra_js += f"doc.activeLayer.opacity = {max(0.0, min(100.0, float(opacity))):.1f};\n"
    if blend_mode and str(blend_mode).lower().strip() in blend_map:
        extra_js += f"doc.activeLayer.blendMode = {blend_map[str(blend_mode).lower().strip()]};\n"

    jsx = f"""
    (function() {{
        if (app.documents.length === 0) return "No active Photoshop document.";
        var doc = app.activeDocument;
        var al = doc.activeLayer;
        {extra_js}
        {op_js}
    }})();
    """
    return _run_jsx(jsx)


def draw_shape_or_fill(
    shape: str = "rectangle",
    x: Optional[float] = None,
    y: Optional[float] = None,
    width: float = 400.0,
    height: float = 250.0,
    fill_color: Any = "#38BDF8",
    layer_name: Optional[str] = None,
    opacity: float = 100.0,
) -> str:
    """Create a filled layer or geometric selection-filled shape in Photoshop."""
    shp = str(shape or "rectangle").lower().strip()
    r, g, b = _hex_to_rgb(fill_color)
    w = max(4.0, float(width or 400.0))
    h = max(4.0, float(height or 250.0))
    op = max(0.0, min(100.0, float(opacity if opacity is not None else 100.0)))

    if shp in ("fill_canvas", "background_fill", "solid"):
        draw_js = (
            "doc.selection.selectAll();"
            f"doc.selection.fill(makePsCol({r}, {g}, {b}));"
            "doc.selection.deselect();"
        )
    elif shp in ("ellipse", "circle"):
        x1_js = f"{float(x):.1f}" if x is not None else f"(docW - {w:.1f}) / 2"
        y1_js = f"{float(y):.1f}" if y is not None else f"(docH - {h:.1f}) / 2"
        draw_js = (
            f"var sx = {x1_js}, sy = {y1_js};"
            f"var idsetd = charIDToTypeID('setd'); var d = new ActionDescriptor();"
            f"var ref = new ActionReference(); ref.putProperty(charIDToTypeID('Chnl'), charIDToTypeID('fsel')); d.putReference(charIDToTypeID('null'), ref);"
            f"var ed = new ActionDescriptor(); ed.putUnitDouble(charIDToTypeID('Top '), charIDToTypeID('#Pxl'), sy);"
            f"ed.putUnitDouble(charIDToTypeID('Left'), charIDToTypeID('#Pxl'), sx);"
            f"ed.putUnitDouble(charIDToTypeID('Btom'), charIDToTypeID('#Pxl'), sy + {h:.1f});"
            f"ed.putUnitDouble(charIDToTypeID('Rght'), charIDToTypeID('#Pxl'), sx + {w:.1f});"
            f"d.putObject(charIDToTypeID('T   '), charIDToTypeID('Elps'), ed); executeAction(idsetd, d, DialogModes.NO);"
            f"doc.selection.fill(makePsCol({r}, {g}, {b})); doc.selection.deselect();"
        )
    else:
        x1_js = f"{float(x):.1f}" if x is not None else f"(docW - {w:.1f}) / 2"
        y1_js = f"{float(y):.1f}" if y is not None else f"(docH - {h:.1f}) / 2"
        draw_js = (
            f"var sx = {x1_js}, sy = {y1_js};"
            f"doc.selection.select([[sx, sy], [sx + {w:.1f}, sy], [sx + {w:.1f}, sy + {h:.1f}], [sx, sy + {h:.1f}]]);"
            f"doc.selection.fill(makePsCol({r}, {g}, {b}));"
            f"doc.selection.deselect();"
        )

    jsx = f"""
    (function() {{
        if (app.documents.length === 0) return "No active Photoshop document.";
        var prevUnits = app.preferences.rulerUnits;
        app.preferences.rulerUnits = Units.PIXELS;
        var doc = app.activeDocument;
        var docW = doc.width.as("px");
        var docH = doc.height.as("px");
        {_jsx_solid_color_helper()}
        var lyr = doc.artLayers.add();
        lyr.name = {_esc_jsx(layer_name or f"Nexa_{shp}")};
        lyr.opacity = {op:.1f};
        {draw_js}
        app.preferences.rulerUnits = prevUnits;
        return "Created Photoshop shape/fill '" + lyr.name + "'.";
    }})();
    """
    return _run_jsx(jsx)


def add_text_layer(
    text: str,
    x: Optional[float] = None,
    y: Optional[float] = None,
    font_size: float = 64.0,
    font_name: Optional[str] = None,
    color: Any = "#FFFFFF",
    align: str = "center",
    drop_shadow: bool = False,
) -> str:
    """Add crisp editable typography (with optional Drop Shadow) in Adobe Photoshop."""
    if not text:
        return "Text content is required."
    r, g, b = _hex_to_rgb(color, (255, 255, 255))
    fs = max(6.0, float(font_size or 64.0))
    just_map = {
        "left": "Justification.LEFT",
        "center": "Justification.CENTER",
        "right": "Justification.RIGHT",
    }
    just_js = just_map.get(str(align or "center").lower(), "Justification.CENTER")
    x_js = f"{float(x):.1f}" if x is not None else "(doc.width.as('px') / 2)"
    y_js = f"{float(y):.1f}" if y is not None else "(doc.height.as('px') / 2)"

    shadow_js = ""
    if drop_shadow:
        shadow_js = (
            "try { var idsetd = charIDToTypeID('setd'); var d = new ActionDescriptor();"
            "var r = new ActionReference(); r.putProperty(charIDToTypeID('Prpr'), charIDToTypeID('Lefx')); r.putEnumerated(charIDToTypeID('Lyr '), charIDToTypeID('Ordn'), charIDToTypeID('Trgt'));"
            "d.putReference(charIDToTypeID('null'), r); var fx = new ActionDescriptor(); var ds = new ActionDescriptor();"
            "ds.putBoolean(charIDToTypeID('enab'), true); ds.putUnitDouble(charIDToTypeID('Opct'), charIDToTypeID('#Prc'), 75);"
            "ds.putUnitDouble(charIDToTypeID('Dstn'), charIDToTypeID('#Pxl'), 8); ds.putUnitDouble(charIDToTypeID('blur'), charIDToTypeID('#Pxl'), 12);"
            "fx.putObject(charIDToTypeID('DrSh'), charIDToTypeID('DrSh'), ds); d.putObject(charIDToTypeID('T   '), charIDToTypeID('Lefx'), fx);"
            "executeAction(idsetd, d, DialogModes.NO); } catch(se) {}"
        )

    jsx = f"""
    (function() {{
        if (app.documents.length === 0) return "No active Photoshop document.";
        var prevUnits = app.preferences.rulerUnits;
        app.preferences.rulerUnits = Units.PIXELS;
        var doc = app.activeDocument;
        {_jsx_solid_color_helper()}
        var lyr = doc.artLayers.add();
        lyr.kind = LayerKind.TEXT;
        var ti = lyr.textItem;
        ti.contents = {_esc_jsx(text)};
        ti.size = {fs:.1f};
        ti.color = makePsCol({r}, {g}, {b});
        ti.justification = {just_js};
        {f'try {{ ti.font = {_esc_jsx(font_name)}; }} catch(fe) {{}}' if font_name else ''}
        ti.position = [{x_js}, {y_js}];
        {shadow_js}
        app.preferences.rulerUnits = prevUnits;
        return "Placed Photoshop text layer '" + ti.contents.slice(0, 40) + "' (" + {fs:.0f} + "px).";
    }})();
    """
    return _run_jsx(jsx)


def adjust_image(
    adjustment: str = "auto_contrast",
    brightness: int = 15,
    contrast: int = 15,
    hue: int = 0,
    saturation: int = 20,
    lightness: int = 0,
    blur_radius: float = 4.0,
) -> str:
    """Apply image retouching adjustments or filters directly to the active Photoshop layer."""
    adj = str(adjustment or "auto_contrast").lower().strip()
    if adj in ("brightness_contrast", "brightness", "contrast"):
        op_js = f"doc.activeLayer.adjustBrightnessContrast({int(brightness)}, {int(contrast)});"
    elif adj in ("hue_saturation", "saturation", "hue", "vibrance"):
        op_js = f"doc.activeLayer.adjustHueSaturation(false, {int(hue)}, {int(saturation)}, {int(lightness)});"
    elif adj == "desaturate":
        op_js = "doc.activeLayer.desaturate();"
    elif adj == "invert":
        op_js = "doc.activeLayer.invert();"
    elif adj == "auto_levels":
        op_js = "doc.activeLayer.autoLevels();"
    elif adj == "auto_contrast":
        op_js = "doc.activeLayer.autoContrast();"
    elif adj in ("sharpen", "unsharp_mask"):
        op_js = "doc.activeLayer.applyUnSharpMask(75, 1.5, 2);"
    elif adj in ("gaussian_blur", "blur"):
        op_js = f"doc.activeLayer.applyGaussianBlur({max(0.2, float(blur_radius or 4.0)):.1f});"
    else:
        return f"Unsupported adjustment '{adj}'. Supported: brightness_contrast, hue_saturation, desaturate, invert, auto_levels, auto_contrast, sharpen, gaussian_blur."

    jsx = f"""
    (function() {{
        if (app.documents.length === 0) return "No active Photoshop document.";
        var doc = app.activeDocument;
        if (doc.activeLayer.isBackgroundLayer) {{ doc.activeLayer.isBackgroundLayer = false; }}
        {op_js}
        return "Applied Photoshop '{adj}' on layer '" + doc.activeLayer.name + "'.";
    }})();
    """
    return _run_jsx(jsx)


def select_and_mask(operation: str = "remove_background", feather_px: float = 1.0) -> str:
    """Run AI Subject Selection, non-destructive background removal via Layer Mask, or selection ops."""
    op = str(operation or "remove_background").lower().strip()
    if op == "select_subject":
        jsx = """
        (function() {
            if (app.documents.length === 0) return "No active Photoshop document.";
            executeAction(stringIDToTypeID("autoCutout"), new ActionDescriptor(), DialogModes.NO);
            return "Selected main subject automatically via Photoshop AI Subject Selection.";
        })();
        """
    elif op in ("remove_background", "remove_bg", "cutout"):
        jsx = f"""
        (function() {{
            if (app.documents.length === 0) return "No active Photoshop document.";
            var doc = app.activeDocument;
            var al = doc.activeLayer;
            if (al.isBackgroundLayer) {{ al.isBackgroundLayer = false; }}
            executeAction(stringIDToTypeID("autoCutout"), new ActionDescriptor(), DialogModes.NO);
            try {{ doc.selection.feather({max(0.0, float(feather_px)):.1f}); }} catch(fe) {{}}
            var idMk = charIDToTypeID("Mk  ");
            var desc = new ActionDescriptor();
            desc.putClass(charIDToTypeID("Nw  "), charIDToTypeID("Chnl"));
            var ref = new ActionReference();
            ref.putEnumerated(charIDToTypeID("Chnl"), charIDToTypeID("Chnl"), charIDToTypeID("Msk "));
            desc.putReference(charIDToTypeID("At  "), ref);
            desc.putEnumerated(charIDToTypeID("Usng"), charIDToTypeID("UsrM"), charIDToTypeID("RvlS"));
            executeAction(idMk, desc, DialogModes.NO);
            return "Removed background cleanly using AI Subject Selection + non-destructive Layer Mask on '" + al.name + "'.";
        }})();
        """
    elif op == "select_all":
        jsx = "(function(){ if(!app.documents.length) return 'No active document.'; app.activeDocument.selection.selectAll(); return 'Selected entire canvas.'; })();"
    elif op == "deselect":
        jsx = "(function(){ if(!app.documents.length) return 'No active document.'; app.activeDocument.selection.deselect(); return 'Deselected.'; })();"
    elif op == "invert_selection":
        jsx = "(function(){ if(!app.documents.length) return 'No active document.'; app.activeDocument.selection.invert(); return 'Inverted selection.'; })();"
    elif op == "feather":
        jsx = f"(function(){{ if(!app.documents.length) return 'No active document.'; app.activeDocument.selection.feather({max(0.5, float(feather_px)):.1f}); return 'Feathered selection by {feather_px:.1f}px.'; }})();"
    else:
        return f"Unsupported selection operation '{op}'."
    return _run_jsx(jsx)


def resize_or_transform(
    operation: str = "resize_image",
    width: Optional[float] = None,
    height: Optional[float] = None,
    angle: float = 90.0,
) -> str:
    """Resize document image, resize canvas, rotate canvas, or flip canvas."""
    op = str(operation or "resize_image").lower().strip()
    if op == "resize_image":
        w_js = f"UnitValue({float(width):.1f}, 'px')" if width is not None else "undefined"
        h_js = f"UnitValue({float(height):.1f}, 'px')" if height is not None else "undefined"
        jsx = f"(function(){{ if(!app.documents.length) return 'No active document.'; app.activeDocument.resizeImage({w_js}, {h_js}, undefined, ResampleMethod.BICUBICSHARPER); return 'Resized Photoshop image.'; }})();"
    elif op == "resize_canvas":
        w_js = f"UnitValue({float(width):.1f}, 'px')" if width is not None else "undefined"
        h_js = f"UnitValue({float(height):.1f}, 'px')" if height is not None else "undefined"
        jsx = f"(function(){{ if(!app.documents.length) return 'No active document.'; app.activeDocument.resizeCanvas({w_js}, {h_js}, AnchorPosition.MIDDLECENTER); return 'Resized Photoshop canvas.'; }})();"
    elif op == "rotate":
        jsx = f"(function(){{ if(!app.documents.length) return 'No active document.'; app.activeDocument.rotateCanvas({float(angle):.1f}); return 'Rotated canvas by {angle} deg.'; }})();"
    elif op == "flip_horizontal":
        jsx = "(function(){ if(!app.documents.length) return 'No active document.'; app.activeDocument.flipCanvas(Direction.HORIZONTAL); return 'Flipped canvas horizontally.'; })();"
    elif op == "flip_vertical":
        jsx = "(function(){ if(!app.documents.length) return 'No active document.'; app.activeDocument.flipCanvas(Direction.VERTICAL); return 'Flipped canvas vertically.'; })();"
    else:
        return f"Unsupported transform/resize operation '{op}'."
    return _run_jsx(jsx)


def export_artwork(format_name: str = "png", filename: Optional[str] = None, quality: int = 10) -> str:
    """Export or save active Photoshop artwork as PNG, JPG, PSD, PDF, or WEBP."""
    fmt = str(format_name or "png").lower().strip().lstrip(".")
    ext = f".{fmt}" if fmt in ("png", "jpg", "jpeg", "psd", "pdf", "webp") else ".png"
    out_p = Path(filename).expanduser() if filename else (_DESKTOP / f"Nexa_PS_{int(time.time())}{ext}")
    if not out_p.is_absolute():
        out_p = _DESKTOP / out_p
    if out_p.suffix.lower() != ext:
        out_p = out_p.with_suffix(ext)
    out_p.parent.mkdir(parents=True, exist_ok=True)
    win_p = str(out_p).replace("\\", "/")

    if fmt == "png":
        jsx = f"""
        (function() {{
            if (app.documents.length === 0) return "No active Photoshop document to export.";
            var opt = new PNGSaveOptions();
            opt.compression = 6;
            opt.interlaced = false;
            app.activeDocument.saveAs(new File({_esc_jsx(win_p)}), opt, true, Extension.LOWERCASE);
            return "Exported PNG to " + {_esc_jsx(str(out_p))};
        }})();
        """
    elif fmt in ("jpg", "jpeg"):
        q = max(1, min(12, int(quality or 10)))
        jsx = f"""
        (function() {{
            if (app.documents.length === 0) return "No active Photoshop document to export.";
            var opt = new JPEGSaveOptions();
            opt.quality = {q};
            app.activeDocument.saveAs(new File({_esc_jsx(win_p)}), opt, true, Extension.LOWERCASE);
            return "Exported JPEG to " + {_esc_jsx(str(out_p))};
        }})();
        """
    elif fmt == "psd":
        jsx = f"""
        (function() {{
            if (app.documents.length === 0) return "No active Photoshop document to save.";
            var opt = new PhotoshopSaveOptions();
            opt.layers = true;
            opt.embedColorProfile = true;
            app.activeDocument.saveAs(new File({_esc_jsx(win_p)}), opt, true, Extension.LOWERCASE);
            return "Saved layered PSD to " + {_esc_jsx(str(out_p))};
        }})();
        """
    elif fmt == "pdf":
        jsx = f"""
        (function() {{
            if (app.documents.length === 0) return "No active Photoshop document to save as PDF.";
            var opt = new PDFSaveOptions();
            opt.layers = false;
            app.activeDocument.saveAs(new File({_esc_jsx(win_p)}), opt, true, Extension.LOWERCASE);
            return "Exported PDF to " + {_esc_jsx(str(out_p))};
        }})();
        """
    elif fmt == "webp":
        jsx = f"""
        (function() {{
            if (app.documents.length === 0) return "No active Photoshop document to export.";
            var opt = new WebPExportOptions();
            app.activeDocument.exportDocument(new File({_esc_jsx(win_p)}), ExportType.SAVEFORWEB, new ExportOptionsSaveForWeb());
            return "Exported WebP to " + {_esc_jsx(str(out_p))};
        }})();
        """
    else:
        return f"Unsupported export format '{fmt}'. Supported: png, jpg, psd, pdf, webp."
    return _run_jsx(jsx)


def batch_process_folder(
    input_dir: str,
    output_dir: Optional[str] = None,
    format_name: str = "png",
    width: Optional[float] = None,
    height: Optional[float] = None,
) -> str:
    """Batch resize and convert all images inside input_dir using Photoshop."""
    in_p = Path(input_dir or "").expanduser()
    if not in_p.exists() or not in_p.is_dir():
        return f"Input directory not found: {in_p}"
    out_p = Path(output_dir).expanduser() if output_dir else (in_p / "nexa_ps_output")
    out_p.mkdir(parents=True, exist_ok=True)
    fmt = str(format_name or "png").lower().strip().lstrip(".")
    in_win = str(in_p).replace("\\", "/")
    out_win = str(out_p).replace("\\", "/")
    w_js = f"UnitValue({float(width):.1f}, 'px')" if width is not None else "undefined"
    h_js = f"UnitValue({float(height):.1f}, 'px')" if height is not None else "undefined"
    resize_js = f"doc.resizeImage({w_js}, {h_js}, undefined, ResampleMethod.BICUBICSHARPER);" if (width or height) else ""
    save_js = "var opt = new JPEGSaveOptions(); opt.quality = 10;" if fmt in ("jpg", "jpeg") else "var opt = new PNGSaveOptions(); opt.compression = 6;"
    ext_s = "jpg" if fmt in ("jpg", "jpeg") else "png"

    jsx = f"""
    (function() {{
        var inFolder = new Folder({_esc_jsx(in_win)});
        var outFolder = new Folder({_esc_jsx(out_win)});
        var files = inFolder.getFiles(/\\.(jpg|jpeg|png|tif|tiff|webp|psd)$/i);
        var count = 0;
        for (var i = 0; i < files.length; i++) {{
            if (!(files[i] instanceof File)) continue;
            var doc = app.open(files[i]);
            {resize_js}
            {save_js}
            var base = files[i].name.replace(/\\.[^\\.]+$/, "");
            doc.saveAs(new File(outFolder.fsName + "/" + base + ".{ext_s}"), opt, true, Extension.LOWERCASE);
            doc.close(SaveOptions.DONOTSAVECHANGES);
            count++;
        }}
        return "Batch processed " + count + " image(s) -> " + {_esc_jsx(str(out_p))};
    }})();
    """
    return _run_jsx(jsx, launch_if_needed=True)


def guide_from_screen(query: str = "") -> str:
    """Capture live screen + Photoshop COM telemetry and explain exact steps & shortcuts."""
    user_q = str(query or "").strip() or "Look at Adobe Photoshop on my screen, diagnose any issue, and give step-by-step guidance with shortcuts."
    telemetry = photoshop_status()

    try:
        from actions.screen_processor import _capture_screen, analyze_image_with_vision, is_last_capture_real
        img_bytes, mime_t = _capture_screen()
        if is_last_capture_real() and img_bytes:
            mentor_prompt = (
                "You are an expert Adobe Photoshop mentor coaching the user on Windows.\n"
                f"Live Photoshop COM Telemetry:\n{telemetry}\n\n"
                f"User's Question / Problem: {user_q}\n\n"
                "Inspect the live screenshot carefully (active tool, top Options bar—Opacity/Flow/Mode, Layers panel, locked Background, active Layer Mask, selection marquee).\n"
                "Explain warmly and clearly in simple Bengali/English:\n"
                "1. What is happening on screen and why.\n"
                "2. Exact step-by-step fix with Windows shortcuts (`V`, `B`, `M`, `W`, `Ctrl+T`, `Ctrl+D`, `Ctrl+J`, `F7`, etc.).\n"
                "3. Keep it crisp and practical."
            )
            return analyze_image_with_vision((img_bytes, mime_t), mentor_prompt)
    except Exception as e:
        print(f"[AdobePhotoshop] Vision coach fallback notice: {e}")

    low = user_q.lower()
    matched = [v for k, v in PS_TROUBLESHOOTING_TIPS.items() if any(tok in low for tok in k.split("_"))]
    tips = "\n".join(f"- {m}" for m in matched) if matched else "\n".join(f"- {v}" for v in PS_TROUBLESHOOTING_TIPS.values())
    return f"Adobe Photoshop Status:\n{telemetry}\n\nPhotoshop Guide & Troubleshooting:\n{tips}"


def list_shortcuts(topic: str = "") -> str:
    """Return quick Adobe Photoshop tool, command & panel shortcuts."""
    q = str(topic or "").lower().strip()
    items: List[str] = []
    for k, (key, desc) in PS_TOOL_SHORTCUTS.items():
        if len(k) > 1 and (not q or q in k or q in desc.lower()):
            items.append(f"Tool '{k}': `{key.upper()}` — {desc}")
    for k, key in PS_ACTION_SHORTCUTS.items():
        if not q or q in k:
            items.append(f"Action '{k}': `{key.upper()}`")
    for k, key in PS_PANEL_SHORTCUTS.items():
        if not q or q in k:
            items.append(f"Panel '{k}': `{key.upper()}`")
    return "\n".join(items[:30]) if items else "\n".join(f"- {v}" for v in PS_TROUBLESHOOTING_TIPS.values())


# ── Unified Tool Entrypoint ───────────────────────────────────────────────────

def adobe_photoshop(
    parameters: dict,
    response=None,
    player=None,
    session_memory=None,
) -> str:
    """Master dispatcher for Adobe Photoshop guidance, mouse/keyboard UI control, and JSX automation."""
    params = parameters or {}
    action = str(params.get("action", "guide")).lower().strip()

    if player:
        player.write_log(f"[Photoshop] action={action}")

    try:
        if action in ("guide", "help", "explain", "diagnose", "inspect"):
            return guide_from_screen(params.get("query") or params.get("text") or params.get("description") or "")

        if action in ("shortcuts", "cheat_sheet", "tips"):
            return list_shortcuts(params.get("query") or params.get("tool") or "")

        if action in ("status", "info", "check"):
            return photoshop_status()

        if action in ("launch", "open_app", "start"):
            return launch_photoshop()

        if action in ("new", "new_document", "create_document"):
            return create_new_document(
                preset=params.get("preset"),
                width=params.get("width"),
                height=params.get("height"),
                resolution=float(params.get("resolution", 72.0)),
                color_mode=params.get("color_mode"),
                fill_background=params.get("fill_background", "transparent"),
                title=params.get("title"),
            )

        if action in ("open_file", "open_image", "place_image", "place"):
            fp = params.get("file_path") or params.get("filename") or ""
            return open_or_place_image(fp, place_as_layer=(action in ("place_image", "place")))

        if action in ("select_tool", "tool"):
            tool_name = str(params.get("tool") or params.get("name") or "move").lower().strip()
            entry = PS_TOOL_SHORTCUTS.get(tool_name)
            if not entry:
                return f"Unknown Photoshop tool '{tool_name}'. Available: {', '.join(k for k in PS_TOOL_SHORTCUTS if len(k) > 1)}"
            _focus_photoshop_window()
            _send_hotkey_combo(entry[0])
            return f"Selected {entry[1]} (`{entry[0].upper()}`)."

        if action in ("shortcut", "hotkey", "action_key"):
            raw = str(params.get("keys") or params.get("command") or params.get("name") or "").lower().strip()
            combo = PS_ACTION_SHORTCUTS.get(raw, raw)
            if not combo:
                return "Provide 'keys' or 'command' (e.g. 'free_transform', 'duplicate_layer', 'ctrl+t')."
            _focus_photoshop_window()
            msg = _send_hotkey_combo(combo)
            return f"Photoshop shortcut executed: {msg} ({raw})."

        if action in ("panel", "toggle_panel"):
            p_name = str(params.get("panel") or params.get("name") or "layers").lower().strip()
            combo = PS_PANEL_SHORTCUTS.get(p_name)
            if not combo:
                return f"No direct shortcut for '{p_name}'. Use action='ui_click' with description='Window menu -> {p_name}'."
            _focus_photoshop_window()
            msg = _send_hotkey_combo(combo)
            return f"Toggled Photoshop '{p_name}' panel ({msg})."

        if action in ("ui_click", "screen_click"):
            desc = str(params.get("description") or params.get("target") or "").strip()
            if not desc:
                return "Provide 'description' of the Photoshop button/panel/menu to click."
            _focus_photoshop_window()
            from actions.computer_control import computer_control
            return computer_control({"action": "screen_click", "description": f"In Adobe Photoshop: {desc}"})

        if action == "canvas_click":
            import pyautogui
            _focus_photoshop_window()
            x, y = int(params.get("x", 0)), int(params.get("y", 0))
            if bool(params.get("double", False)):
                pyautogui.doubleClick(x, y)
                return f"Double-clicked Photoshop canvas at ({x}, {y})."
            pyautogui.click(x, y, button=str(params.get("button", "left")).lower())
            return f"Clicked Photoshop canvas at ({x}, {y})."

        if action == "canvas_drag":
            import pyautogui
            _focus_photoshop_window()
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
            return f"Dragged on Photoshop canvas from ({x1},{y1}) to ({x2},{y2})."

        if action in ("layer", "manage_layer", "unlock_background", "new_layer", "duplicate_layer", "flatten", "add_mask"):
            op = params.get("operation") or params.get("command") or (action if action not in ("layer", "manage_layer") else "new_layer")
            if op == "duplicate_layer":
                op = "duplicate"
            return manage_layer(
                operation=op,
                layer_name=params.get("layer_name") or params.get("name"),
                opacity=params.get("opacity"),
                blend_mode=params.get("blend_mode"),
            )

        if action in ("draw_shape", "fill_canvas", "shape"):
            shp = params.get("shape") or ("fill_canvas" if action == "fill_canvas" else "rectangle")
            return draw_shape_or_fill(
                shape=shp,
                x=params.get("x"),
                y=params.get("y"),
                width=float(params.get("width", 400.0)),
                height=float(params.get("height", 250.0)),
                fill_color=params.get("fill_color") or params.get("color") or "#38BDF8",
                layer_name=params.get("layer_name") or params.get("name"),
                opacity=float(params.get("opacity", 100.0)),
            )

        if action in ("add_text", "text", "type_layer"):
            return add_text_layer(
                text=params.get("text", ""),
                x=params.get("x"),
                y=params.get("y"),
                font_size=float(params.get("font_size", 64.0)),
                font_name=params.get("font_name"),
                color=params.get("color") or params.get("fill_color") or "#FFFFFF",
                align=params.get("align", "center"),
                drop_shadow=bool(params.get("drop_shadow", False)),
            )

        if action in ("adjust", "adjust_image", "filter", "retouch"):
            adj = params.get("adjustment") or params.get("command") or "auto_contrast"
            return adjust_image(
                adjustment=adj,
                brightness=int(params.get("brightness", 15)),
                contrast=int(params.get("contrast", 15)),
                hue=int(params.get("hue", 0)),
                saturation=int(params.get("saturation", 20)),
                lightness=int(params.get("lightness", 0)),
                blur_radius=float(params.get("blur_radius", 4.0)),
            )

        if action in ("select_and_mask", "select_subject", "remove_background", "remove_bg", "deselect", "select_all"):
            op = params.get("operation") or params.get("command") or (action if action != "select_and_mask" else "remove_background")
            return select_and_mask(operation=op, feather_px=float(params.get("feather_px", 1.0)))

        if action in ("resize", "resize_crop", "resize_image", "resize_canvas", "rotate", "flip_horizontal", "flip_vertical"):
            op = params.get("operation") or (action if action not in ("resize", "resize_crop") else "resize_image")
            return resize_or_transform(
                operation=op,
                width=params.get("width"),
                height=params.get("height"),
                angle=float(params.get("angle", 90.0)),
            )

        if action in ("batch", "batch_process"):
            return batch_process_folder(
                input_dir=params.get("input_dir", ""),
                output_dir=params.get("output_dir"),
                format_name=params.get("format", "png"),
                width=params.get("width"),
                height=params.get("height"),
            )

        if action in ("export", "save_export"):
            return export_artwork(
                format_name=params.get("format", "png"),
                filename=params.get("filename") or params.get("output_path"),
                quality=int(params.get("quality", 10)),
            )

        if action in ("run_jsx", "jsx", "script"):
            code = params.get("jsx_code") or params.get("code") or ""
            if not code.strip():
                return "ExtendScript 'jsx_code' is required."
            return _run_jsx(code)

        return f"Unknown Adobe Photoshop action '{action}'."
    except Exception as e:
        return f"Adobe Photoshop Error: {e}"


TOOL = {
    "name": "adobe_photoshop",
    "description": (
        "Master Adobe Photoshop Live AI Coach & Full Automation Tool: "
        "1. Live Screen Guidance (`guide`, `shortcuts`, `status`): Captures screen + reads live Photoshop document/layer/selection state to diagnose mistakes and give shortcuts. "
        "2. Mouse & Keyboard Control (`select_tool`, `shortcut`, `panel`, `ui_click`, `canvas_click`, `canvas_drag`): Switches tools/panels, fires shortcuts, clicks/drags with Shift/Alt. "
        "3. Full ExtendScript COM Automation (`launch`, `new_document`, `open_file`, `place_image`, `manage_layer`, `draw_shape`, `fill_canvas`, `add_text`, `adjust_image`, `select_subject`, `remove_background`, `resize_crop`, `batch_process`, `export`, `run_jsx`)."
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
                    "guide | shortcuts | status | launch | new_document | open_file | place_image | "
                    "select_tool | shortcut | panel | ui_click | canvas_click | canvas_drag | "
                    "manage_layer | unlock_background | new_layer | duplicate_layer | add_mask | flatten | "
                    "draw_shape | fill_canvas | add_text | adjust_image | select_subject | remove_background | "
                    "resize_crop | batch_process | export | run_jsx"
                ),
            },
            "query": {"type": "STRING", "description": "User question or difficulty in Photoshop for action='guide' or 'shortcuts'"},
            "tool": {"type": "STRING", "description": "Photoshop tool: move, marquee, lasso, quick_selection, magic_wand, crop, eyedropper, spot_healing, brush, clone_stamp, eraser, gradient, pen, type, shape"},
            "keys": {"type": "STRING", "description": "Shortcut string e.g. 'ctrl+t', 'ctrl+j', 'ctrl+alt+g', or command name"},
            "panel": {"type": "STRING", "description": "Panel: layers, brushes, color, info, actions"},
            "description": {"type": "STRING", "description": "Visual target description for ui_click"},
            "preset": {"type": "STRING", "description": "Canvas preset: youtube_thumbnail | instagram_post | instagram_story | square_1080 | facebook_cover | banner_web | logo_1000 | passport_photo | a4_print | business_card"},
            "width": {"type": "NUMBER", "description": "Canvas/image/shape width in pixels"},
            "height": {"type": "NUMBER", "description": "Canvas/image/shape height in pixels"},
            "resolution": {"type": "NUMBER", "description": "DPI resolution (72 or 300)"},
            "color_mode": {"type": "STRING", "description": "RGB | CMYK"},
            "fill_background": {"type": "STRING", "description": "transparent | white | background"},
            "file_path": {"type": "STRING", "description": "Input image/PSD file path"},
            "operation": {"type": "STRING", "description": "Sub-operation for manage_layer, select_and_mask, or resize_crop"},
            "layer_name": {"type": "STRING", "description": "Layer name"},
            "opacity": {"type": "NUMBER", "description": "Layer opacity 0-100"},
            "blend_mode": {"type": "STRING", "description": "normal | multiply | screen | overlay | soft_light | hard_light"},
            "shape": {"type": "STRING", "description": "rectangle | ellipse | circle | fill_canvas"},
            "fill_color": {"type": "STRING", "description": "Hex color e.g. '#38BDF8' or color name"},
            "text": {"type": "STRING", "description": "Text string for add_text"},
            "font_name": {"type": "STRING", "description": "PostScript/system font name"},
            "font_size": {"type": "NUMBER", "description": "Font size in px"},
            "drop_shadow": {"type": "BOOLEAN", "description": "Add Drop Shadow layer style to text"},
            "adjustment": {"type": "STRING", "description": "brightness_contrast | hue_saturation | desaturate | invert | auto_levels | auto_contrast | sharpen | gaussian_blur"},
            "brightness": {"type": "INTEGER", "description": "Brightness -150..150"},
            "contrast": {"type": "INTEGER", "description": "Contrast -50..100"},
            "saturation": {"type": "INTEGER", "description": "Saturation -100..100"},
            "blur_radius": {"type": "NUMBER", "description": "Gaussian Blur radius in px"},
            "input_dir": {"type": "STRING", "description": "Source folder for batch_process"},
            "output_dir": {"type": "STRING", "description": "Output folder for batch_process"},
            "format": {"type": "STRING", "description": "Export format: png | jpg | psd | pdf | webp"},
            "filename": {"type": "STRING", "description": "Output file path"},
            "jsx_code": {"type": "STRING", "description": "Custom ExtendScript code for Adobe Photoshop"},
        },
        "required": ["action"],
    },
    "handler": adobe_photoshop,
}
