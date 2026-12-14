"""
Comprehensive verification suite for Adobe Illustrator integration:
- ActionLoader discovery & TOOL schema validation
- Central ToolPolicy & ToolRegistry registration
- Prompt builder & core prompt guidance
- open_app alias & Windows executable resolution
- desktop_automator step dispatch
- Live screen mentor (guide_from_screen + offline fallback)
- Mouse/keyboard UI control (select_tool, shortcut, panel, canvas_click, canvas_drag)
- Precision COM/JSX vector generation (RGB + CMYK makeCol, TextFrame, Grid, Export)
"""

from __future__ import annotations

import json
import sys
import types
import unittest
from pathlib import Path
from unittest.mock import MagicMock, patch

ROOT = Path(__file__).resolve().parent.parent
if str(ROOT) not in sys.path:
    sys.path.insert(0, str(ROOT))

from core.action_loader import discover_actions
from core.nexa_tool_policy import ConfirmationRule, _BASE_POLICIES, evaluate_tool_policy
from core.nexa_tool_registry import ToolRegistry
from core.nexa_system_prompt_builder import NexaSystemPromptBuilder


class TestAdobeIllustratorRegistration(unittest.TestCase):
    def test_action_loader_discovers_adobe_illustrator(self):
        reg = discover_actions(ROOT / "actions")
        entry = reg.get_record("adobe_illustrator")
        self.assertIsNotNone(entry, "adobe_illustrator action must be auto-discovered")
        self.assertEqual(entry.name, "adobe_illustrator")
        self.assertEqual(entry.risk_level.name, "R1_REVERSIBLE")
        self.assertFalse(entry.requires_confirmation)
        self.assertTrue(entry.undo_supported)
        self.assertIn("guide", entry.parameters["properties"]["action"]["description"])

    def test_tool_policy_and_registry(self):
        self.assertIn("adobe_illustrator", _BASE_POLICIES)
        pol = _BASE_POLICIES["adobe_illustrator"]
        self.assertEqual(pol.confirmation_rule, ConfirmationRule.NEVER)
        self.assertFalse(pol.permission_required)

        for act_name in ("guide", "select_tool", "draw_shape", "export", "run_jsx"):
            eval_res = evaluate_tool_policy("adobe_illustrator", {"action": act_name})
            self.assertTrue(eval_res.allowed, f"adobe_illustrator action='{act_name}' should be allowed")
            self.assertFalse(eval_res.needs_confirmation, f"adobe_illustrator action='{act_name}' should not stall")

        meta = ToolRegistry.get_instance().get_tool("adobe_illustrator")
        self.assertIsNotNone(meta)
        self.assertFalse(meta.requires_confirmation)
        self.assertTrue(meta.reversible)

    def test_prompt_builder_includes_illustrator(self):
        builder = NexaSystemPromptBuilder()
        l1, _ = builder.build_layer_1_identity()
        l4, _ = builder.build_layer_4_safety_policy()
        self.assertIn("Adobe Illustrator", l1)
        self.assertIn("adobe_illustrator", l4)

        prompt_txt = (ROOT / "core" / "prompt.txt").read_text(encoding="utf-8")
        self.assertIn("adobe_illustrator", prompt_txt)


class TestIllustratorLauncherAndAutomator(unittest.TestCase):
    def test_open_app_aliases_and_windows_launch(self):
        from actions import open_app

        self.assertEqual(open_app._normalize("adobe illustrator"), "Illustrator.exe")
        self.assertEqual(open_app._normalize("illustrator"), "Illustrator.exe")

        fake_exe = MagicMock(spec=Path)
        fake_exe.exists.return_value = True
        fake_exe.__str__ = lambda self: r"C:\Program Files\Adobe\Adobe Illustrator 2025\Support Files\Contents\Windows\Illustrator.exe"

        with patch("actions.adobe_illustrator._find_illustrator_exe", return_value=fake_exe), \
             patch("actions.open_app.subprocess.Popen") as popen_mock, \
             patch("actions.open_app.time.sleep"):
            ok = open_app._launch_windows("Illustrator.exe")
            self.assertTrue(ok)
            popen_mock.assert_called_once()
            self.assertIn("Illustrator.exe", popen_mock.call_args[0][0][0])

    def test_desktop_automator_dispatch(self):
        from actions.desktop_automator import run_action_step

        with patch("actions.adobe_illustrator.adobe_illustrator", return_value="OK-AI") as mock_ai:
            res = run_action_step({"type": "illustrator", "action": "shortcuts", "query": "pen"})
            self.assertEqual(res, "OK-AI")
            mock_ai.assert_called_once()


class TestIllustratorJSXAndUIControl(unittest.TestCase):
    def test_jsx_commands_and_cmyk_rgb_color_helper(self):
        from actions import adobe_illustrator as ai

        captured_jsx = []
        fake_com = MagicMock()

        def _fake_do_js(code: str):
            captured_jsx.append(code)
            if "open_documents" in code:
                return json.dumps({"open_documents": 1, "active_doc": "Poster.ai", "color_space": "DocumentColorSpace.CMYK"})
            return "JSX-OK"

        fake_com.DoJavaScript.side_effect = _fake_do_js

        with patch.object(ai, "_get_illustrator_com", return_value=fake_com):
            # New CMYK business card document
            out_doc = ai.adobe_illustrator({"action": "new_document", "preset": "business_card", "title": "NexaCard"})
            self.assertEqual(out_doc, "JSX-OK")
            self.assertIn("DocumentColorSpace.CMYK", captured_jsx[-1])
            self.assertIn("NexaCard", captured_jsx[-1])

            # Draw shape uses CMYK-safe makeCol
            ai.adobe_illustrator({"action": "draw_shape", "shape": "rounded_rect", "fill_color": "#FF5733", "stroke_color": "#111111"})
            self.assertIn("function makeCol", captured_jsx[-1])
            self.assertIn("DocumentColorSpace.CMYK", captured_jsx[-1])

            # Add text uses CMYK-safe makeCol
            ai.adobe_illustrator({"action": "add_text", "text": "Rohit Studio", "font_size": 36, "fill_color": "#FFFFFF"})
            self.assertIn("function makeCol", captured_jsx[-1])
            self.assertIn("Rohit Studio", captured_jsx[-1])

            # Style selection handles both PathItem and TextFrame via makeCol
            ai.adobe_illustrator({"action": "style_selection", "fill_color": "#0EA5E9", "stroke_color": "none", "opacity": 85})
            self.assertIn("function makeCol", captured_jsx[-1])
            self.assertIn("it.typename === 'TextFrame'", captured_jsx[-1])

            # Align, Transform, Grid, Pathfinder, Export formats
            ai.adobe_illustrator({"action": "align", "alignment": "center"})
            ai.adobe_illustrator({"action": "transform", "dx": 10, "dy": -5, "angle": 45})
            ai.adobe_illustrator({"action": "create_grid", "rows": 3, "cols": 4})
            ai.adobe_illustrator({"action": "pathfinder", "command": "unite"})
            self.assertIn("Live Pathfinder Add", captured_jsx[-1])

            for fmt in ("png", "svg", "pdf", "ai"):
                ai.adobe_illustrator({"action": "export", "format": fmt, "filename": f"C:/tmp/test_out.{fmt}"})
                self.assertGreater(len(captured_jsx[-1]), 20)

    def test_keyboard_and_mouse_ui_actions(self):
        from actions import adobe_illustrator as ai

        fake_pyautogui = types.SimpleNamespace(
            press=MagicMock(),
            hotkey=MagicMock(),
            click=MagicMock(),
            doubleClick=MagicMock(),
            keyDown=MagicMock(),
            keyUp=MagicMock(),
            moveTo=MagicMock(),
            mouseDown=MagicMock(),
            mouseUp=MagicMock(),
        )

        with patch.dict(sys.modules, {"pyautogui": fake_pyautogui}), \
             patch.object(ai, "_focus_illustrator_window", return_value=True) as focus_mock:
            res_tool = ai.adobe_illustrator({"action": "select_tool", "tool": "pen"})
            self.assertIn("Pen Tool", res_tool)
            fake_pyautogui.press.assert_called_with("p")

            res_key = ai.adobe_illustrator({"action": "shortcut", "command": "outline_text"})
            self.assertIn("ctrl+shift+o", res_key.lower())
            fake_pyautogui.hotkey.assert_called_with("ctrl", "shift", "o")

            res_panel = ai.adobe_illustrator({"action": "panel", "panel": "layers"})
            self.assertIn("f7", res_panel.lower())

            ai.adobe_illustrator({"action": "canvas_drag", "x1": 100, "y1": 100, "x2": 300, "y2": 300, "hold_shift": True, "hold_alt": True})
            fake_pyautogui.keyDown.assert_any_call("shift")
            fake_pyautogui.keyDown.assert_any_call("alt")
            fake_pyautogui.keyUp.assert_any_call("shift")
            fake_pyautogui.keyUp.assert_any_call("alt")
            self.assertGreaterEqual(focus_mock.call_count, 4)

    def test_live_screen_guide_and_offline_fallback(self):
        from actions import adobe_illustrator as ai

        with patch.object(ai, "illustrator_status", return_value='{"running": true}'), \
             patch("actions.screen_processor._capture_screen", return_value=(b"PNGDATA", "image/png")), \
             patch("actions.screen_processor.is_last_capture_real", return_value=True), \
             patch("actions.screen_processor.analyze_image_with_vision", return_value="Press Ctrl+Shift+O to convert text to outlines.") as vision_mock:
            ans = ai.adobe_illustrator({"action": "guide", "query": "আমার টেক্সট ক্রপ বা আউটলাইন হচ্ছে না"})
            self.assertIn("Ctrl+Shift+O", ans)
            vision_mock.assert_called_once()
            self.assertIn("Live Illustrator COM Telemetry", vision_mock.call_args[0][1])

        # Offline fallback when screen capture is unavailable
        with patch.object(ai, "illustrator_status", return_value='{"running": false}'), \
             patch("actions.screen_processor.is_last_capture_real", return_value=False), \
             patch("actions.screen_processor._capture_screen", return_value=(b"", "image/png")):
            fallback = ai.adobe_illustrator({"action": "guide", "query": "pen tool কাজ করছে না"})
            self.assertIn("Pen", fallback)

    def test_list_shortcuts_filtering(self):
        from actions import adobe_illustrator as ai

        res = ai.adobe_illustrator({"action": "shortcuts", "query": "shape_builder"})
        self.assertIn("SHIFT+M", res)

    def test_process_guard_and_nonblocking_com(self):
        from actions import adobe_illustrator as ai

        helper_proc = MagicMock()
        helper_proc.info = {"pid": 1001, "name": "CreativeCloudIllustratorHelper.exe"}
        real_proc = MagicMock()
        real_proc.info = {"pid": 9999, "name": "Illustrator.exe"}

        with patch("psutil.process_iter", return_value=[helper_proc]):
            self.assertFalse(ai._is_illustrator_running())

        with patch("psutil.process_iter", return_value=[real_proc]):
            self.assertTrue(ai._is_illustrator_running())
            with patch("win32com.client.GetActiveObject", side_effect=OSError("Busy")), \
                 patch("win32com.client.Dispatch") as dispatch_mock:
                self.assertIsNone(ai._get_illustrator_com(launch_if_needed=False))
                dispatch_mock.assert_not_called()

        # Status returns valid JSON without crashing even when running without COM/window
        with patch.object(ai, "_is_illustrator_running", return_value=True), \
             patch.object(ai, "_find_illustrator_window", return_value=(False, "")), \
             patch.object(ai, "_get_illustrator_com", return_value=None):
            parsed = json.loads(ai.illustrator_status())
            self.assertTrue(parsed["running"])
            self.assertFalse(parsed["window_open"])
            self.assertFalse(parsed["com_connected"])
            self.assertIn("telemetry_note", parsed)

        # IPC CLI fallback writes & retrieves result file when window is open without COM ROT
        def _fake_popen(cmd, **_kw):
            jsx_src = Path(cmd[1]).read_text(encoding="utf-8")
            import re
            m = re.search(r'new File\("([^"]+)"\)', jsx_src)
            self.assertIsNotNone(m)
            Path(m.group(1)).write_text("CLI-JSX-OK", encoding="utf-8")
            return MagicMock()

        fake_exe = MagicMock(spec=Path)
        fake_exe.exists.return_value = True
        fake_exe.__str__ = lambda _self: r"C:\Program Files\Adobe\Adobe Illustrator 2025\Support Files\Contents\Windows\Illustrator.exe"

        with patch.object(ai, "_get_illustrator_com", return_value=None), \
             patch.object(ai, "_find_illustrator_window", return_value=(True, "Adobe Illustrator")), \
             patch.object(ai, "_find_illustrator_exe", return_value=fake_exe), \
             patch("actions.adobe_illustrator.subprocess.Popen", side_effect=_fake_popen):
            cli_out = ai._run_jsx("(function(){ return 'hi'; })();", launch_if_needed=False)
            self.assertEqual(cli_out, "CLI-JSX-OK")

    def test_nexa_adobe_mcp_bundled_engines_and_skills(self):
        from actions.nexa_adobe_mcp import nexa_adobe_mcp
        from actions.skill_runner import nexa_skill
        from core.nexa_adobe_mcp import NexaAdobeMCPEngine

        engine = NexaAdobeMCPEngine.get_instance()
        try:
            res_ai = nexa_adobe_mcp({"action": "search", "app": "illustrator", "query": "crop"})
            self.assertIn("create_crop_marks", res_ai)

            info_ai = nexa_adobe_mcp({"action": "info", "app": "illustrator", "tool_name": "check_contrast"})
            self.assertIn("Tool: check_contrast (app=illustrator)", info_ai)

            res_ps = nexa_adobe_mcp({"action": "search", "app": "photoshop", "query": "sticker"})
            self.assertIn("photoshop_recipe_sticker_outline", res_ps)

            info_ps = nexa_adobe_mcp({"action": "info", "app": "photoshop", "tool_name": "photoshop_recipe_remove_background"})
            self.assertIn("Tool: photoshop_recipe_remove_background (app=photoshop)", info_ps)

            sk_list = nexa_skill({"action": "list", "query": "photoshop"})
            self.assertIn("photoshop_recipes", sk_list)
            self.assertIn("photoshop_remove_background", sk_list)

            sk_read = nexa_skill({"action": "read", "skill_name": "photoshop_recipes"})
            self.assertIn("photoshop_recipe_sticker_outline", sk_read)
        finally:
            engine.shutdown()


if __name__ == "__main__":
    unittest.main()
