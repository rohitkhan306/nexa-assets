"""
tests/test_office_suite_advanced.py — Verification of Advanced Student, Office & Court Features
"""
import sys
import tempfile
import unittest
from pathlib import Path

ROOT_DIR = Path(__file__).resolve().parent.parent
if str(ROOT_DIR) not in sys.path:
    sys.path.insert(0, str(ROOT_DIR))

from actions.office_suite import office_suite, TOOL


class TestOfficeSuiteAdvanced(unittest.TestCase):

    def setUp(self):
        self._tmp = tempfile.TemporaryDirectory()
        self.tmp_dir = Path(self._tmp.name)

    def tearDown(self):
        self._tmp.cleanup()

    def test_01_word_legal_template_page_size_append_replace_and_read(self):
        import docx

        doc_path = self.tmp_dir / "court_draft.docx"
        res = office_suite({
            "app": "word",
            "action": "create",
            "template": "legal_notice",
            "filename": str(doc_path),
            "open_after": False,
        })
        self.assertIn("created successfully", res)
        self.assertTrue(doc_path.exists())

        # Verify Legal size (8.5 x 14 in)
        d = docx.Document(str(doc_path))
        self.assertAlmostEqual(d.sections[0].page_height.inches, 14.0, places=1)

        # Placeholder replacement
        rep_res = office_suite({
            "app": "word",
            "action": "replace",
            "filename": str(doc_path),
            "replacements": {
                "[Case Number]": "CR-2026-441",
                "[Petitioner / Plaintiff Name]": "Md. Karim",
                "[Respondent / Defendant Name]": "Mr. X",
            },
            "open_after": False,
        })
        self.assertIn("Replaced", rep_res)

        # Append extra paragraph & bullets
        app_res = office_suite({
            "app": "word",
            "action": "append",
            "filename": str(doc_path),
            "content": "Additional annexure list:",
            "bullets": ["Copy of NID", "Receipt No. 102"],
            "open_after": False,
        })
        self.assertIn("Updated Word document", app_res)

        read_out = office_suite({"app": "word", "action": "read", "filename": str(doc_path)})
        self.assertIn("CR-2026-441", read_out)
        self.assertIn("Md. Karim", read_out)
        self.assertIn("Copy of NID", read_out)

    def test_02_word_student_cover_bengali_font_and_headers(self):
        doc_path = self.tmp_dir / "assignment.docx"
        res = office_suite({
            "app": "word",
            "action": "create",
            "template": "assignment_cover",
            "font_name": "Nikosh",
            "font_size": 12,
            "header_text": "Department of CSE",
            "page_numbers": True,
            "filename": str(doc_path),
            "open_after": False,
        })
        self.assertIn("created successfully", res)
        read_out = office_suite({"app": "word", "action": "read", "filename": str(doc_path)})
        self.assertIn("Department of CSE", read_out)
        self.assertIn("Assignment / Lab Report", read_out)

    def test_03_excel_marksheet_template_edit_read_and_csv(self):
        xlsx_path = self.tmp_dir / "marksheet.xlsx"
        res = office_suite({
            "app": "excel",
            "action": "create",
            "template": "student_marksheet",
            "filename": str(xlsx_path),
            "open_after": False,
        })
        self.assertIn("created successfully", res)
        self.assertTrue(xlsx_path.exists())

        # Edit: update cell & append row & add new sheet
        edit_res = office_suite({
            "app": "excel",
            "action": "edit",
            "filename": str(xlsx_path),
            "cell_updates": {"C2": 95},
            "append_rows": [["ICT", 100, 28, '=IF(C6>=33,"Pass","Fail")']],
            "open_after": False,
        })
        self.assertIn("Updated Excel workbook", edit_res)

        add_sheet_res = office_suite({
            "app": "excel",
            "action": "add_sheet",
            "filename": str(xlsx_path),
            "title": "Summary",
            "cell_updates": {"A1": "Reviewed"},
            "open_after": False,
        })
        self.assertIn("Summary", add_sheet_res)

        read_out = office_suite({"app": "excel", "action": "read", "filename": str(xlsx_path), "sheet_name": "Marksheet"})
        self.assertIn("95", read_out)
        self.assertIn("ICT", read_out)
        self.assertIn("Summary", read_out)

        # Convert Excel -> CSV -> Excel
        csv_path = self.tmp_dir / "marksheet.csv"
        to_csv = office_suite({
            "app": "excel",
            "action": "to_csv",
            "filename": str(xlsx_path),
            "output_path": str(csv_path),
            "open_after": False,
        })
        self.assertIn("Converted Excel to CSV", to_csv)
        self.assertTrue(csv_path.exists())

        back_xlsx = self.tmp_dir / "from_csv.xlsx"
        from_csv = office_suite({
            "app": "excel",
            "action": "from_csv",
            "filename": str(csv_path),
            "output_path": str(back_xlsx),
            "open_after": False,
        })
        self.assertIn("created successfully", from_csv)
        self.assertTrue(back_xlsx.exists())

    def test_04_powerpoint_themed_slides_speaker_notes_read_and_add(self):
        ppt_path = self.tmp_dir / "thesis.pptx"
        res = office_suite({
            "app": "powerpoint",
            "action": "create",
            "title": "AI in Legal Automation",
            "subtitle": "Research Seminar",
            "theme": "academic_teal",
            "slides": [
                {"title": "Introduction", "bullets": ["Problem", "Scope"], "speaker_notes": "Greet the jury first."},
            ],
            "filename": str(ppt_path),
            "open_after": False,
        })
        self.assertIn("created successfully", res)

        add_res = office_suite({
            "app": "powerpoint",
            "action": "add_slide",
            "filename": str(ppt_path),
            "theme": "academic_teal",
            "slides": [{"title": "Conclusion", "bullets": ["Fast drafting", "Accurate review"]}],
            "open_after": False,
        })
        self.assertIn("Total: 3", add_res)

        read_out = office_suite({"app": "powerpoint", "action": "read", "filename": str(ppt_path)})
        self.assertIn("AI in Legal Automation", read_out)
        self.assertIn("Greet the jury first", read_out)
        self.assertIn("Conclusion", read_out)

    def test_05_tool_schema_exposes_all_new_capabilities(self):
        props = TOOL["parameters"]["properties"]
        for key in ("template", "page_size", "font_name", "replacements", "cell_updates", "sheets", "theme", "highlight_rules", "operation", "target_cell", "start_cell", "create_new"):
            self.assertIn(key, props)

    def test_06_live_active_excel_com_inspection_autosum_and_inplace_edit(self):
        import types
        from unittest.mock import patch

        grid = {(2, 2): 10, (3, 2): 20, (4, 2): 30}

        class _Cell:
            def __init__(self, r, c):
                self._r = r
                self._c = c
                self.Font = types.SimpleNamespace(Bold=False)
                self.Rows = types.SimpleNamespace(Count=1)
                self.Columns = types.SimpleNamespace(Count=1)

            def Cells(self, r_off, c_off):
                return _Cell(self._r + r_off - 1, self._c + c_off - 1)

            @property
            def Row(self):
                return self._r

            @property
            def Column(self):
                return self._c

            @property
            def Address(self):
                return f"${chr(64 + self._c)}${self._r}"

            @property
            def Value(self):
                return grid.get((self._r, self._c))

            @Value.setter
            def Value(self, v):
                grid[(self._r, self._c)] = v

            @property
            def Formula(self):
                v = grid.get((self._r, self._c))
                return v if isinstance(v, str) and v.startswith("=") else ""

            @Formula.setter
            def Formula(self, f):
                # Evaluate simple =SUM(B2:B4) cleanly in fake COM
                if f == "=SUM(B2:B4)":
                    grid[(self._r, self._c)] = 60
                else:
                    grid[(self._r, self._c)] = f

            def Select(self):
                fake_excel.ActiveCell = self
                fake_excel.Selection = _Range(self._r, self._c, 1, 1)

        class _Range:
            def __init__(self, row, col, n_rows, n_cols):
                self.Row = row
                self.Column = col
                self.Rows = types.SimpleNamespace(Count=n_rows)
                self.Columns = types.SimpleNamespace(Count=n_cols, AutoFit=lambda: None)
                self.Address = (
                    f"${chr(64 + col)}${row}:${chr(64 + col + n_cols - 1)}${row + n_rows - 1}"
                    if (n_rows > 1 or n_cols > 1)
                    else f"${chr(64 + col)}${row}"
                )

            def Cells(self, r_off, c_off):
                return _Cell(self.Row + r_off - 1, self.Column + c_off - 1)

        class _Sheet:
            Name = "Sheet1"
            UsedRange = types.SimpleNamespace(
                Row=2, Column=2,
                Rows=types.SimpleNamespace(Count=4),
                Columns=types.SimpleNamespace(Count=1, AutoFit=lambda: None),
                Address="$B$2:$B$5",
                Cells=lambda r, c: _Cell(1 + r, 1 + c),
            )

            def Cells(self, r, c):
                return _Cell(r, c)

            def Range(self, coord):
                col_c = ord(coord[0].upper()) - 64
                row_r = int(coord[1:])
                return _Cell(row_r, col_c)

            def Calculate(self):
                pass

        ws = _Sheet()
        wb = types.SimpleNamespace(Name="LiveBudget.xlsx")
        fake_excel = types.SimpleNamespace(
            Workbooks=types.SimpleNamespace(Count=1),
            ActiveWorkbook=wb,
            ActiveSheet=ws,
            ActiveCell=_Cell(2, 2),
            Selection=_Range(2, 2, 3, 1),  # B2:B4 selected
        )

        com_calls = {"coinit": 0, "couninit": 0}
        fake_pythoncom = types.SimpleNamespace(
            CoInitialize=lambda: com_calls.__setitem__("coinit", com_calls["coinit"] + 1),
            CoUninitialize=lambda: com_calls.__setitem__("couninit", com_calls["couninit"] + 1),
        )
        fake_win32com = types.SimpleNamespace(
            client=types.SimpleNamespace(
                GetActiveObject=lambda prog: fake_excel if "Excel" in prog else None
            )
        )

        with patch.dict("sys.modules", {"pythoncom": fake_pythoncom, "win32com": fake_win32com, "win32com.client": fake_win32com.client}):
            insp = office_suite({"app": "excel", "action": "inspect_active"})
            self.assertIn("LiveBudget.xlsx", insp)
            self.assertIn("Selection: B2:B4", insp)

            # Auto-sum multi-cell selection B2:B4 -> puts sum in B5
            res = office_suite({"app": "excel", "action": "auto_sum"})
            self.assertIn("SUM(B2:B4)", res)
            self.assertIn("B5 = 60", res)
            self.assertEqual(grid[(5, 2)], 60)

            # Single empty cell selection B5 -> detects B2:B4 above and calculates into B5
            grid[(5, 2)] = None
            fake_excel.ActiveCell = _Cell(5, 2)
            fake_excel.Selection = _Range(5, 2, 1, 1)
            res2 = office_suite({"app": "excel", "action": "auto_sum"})
            self.assertIn("SUM(B2:B4)", res2)
            self.assertEqual(grid[(5, 2)], 60)

            # In-place list write WITHOUT filename uses active open workbook instead of creating duplicate file
            fake_excel.ActiveCell = _Cell(1, 1)
            res3 = office_suite({"app": "excel", "action": "create", "data": [["Item", "Qty"], ["Pen", 5]]})
            self.assertIn("LiveBudget.xlsx", res3)
            self.assertEqual(grid[(1, 1)], "Item")
            self.assertEqual(grid[(2, 2)], 5)
            self.assertGreaterEqual(com_calls["coinit"], 4)
            self.assertEqual(com_calls["coinit"], com_calls["couninit"])

    def test_07_nexa_hands_win32_hotkey_and_computer_control_focus_helpers(self):
        from unittest.mock import patch
        from actions.nexa_hands import NexaHands
        import actions.computer_control as cc

        sent_vks = []
        hands = NexaHands()
        with patch.object(hands, "_send_vk_event", side_effect=lambda vk, key_up=False: sent_vks.append((vk, key_up))):
            hands.hotkey("ctrl", "a")
        # Press Ctrl, Press A, Release A, Release Ctrl (balanced LIFO order)
        self.assertEqual(sent_vks, [(0x11, False), (ord("A"), False), (ord("A"), True), (0x11, True)])
        self.assertTrue(callable(cc._activate_hwnd_win32))
        self.assertTrue(callable(cc._ensure_non_nexa_foreground))

    def test_08_excel_wide_sheet_inspect_53_rows_and_filter_move_p_to_s(self):
        import types
        from unittest.mock import patch
        from actions.office_suite import _col_index_to_letter

        sample_nums = [
            20000, 1200, 3000, 18000, 5000, 12000, 5000, 800, 1500, 4000,
            1000, 3000, 5000, 200, 20000, 1200, 3000, 18000, 5000, 12000,
            5000, 800, 1500, 4000, 1000, 3000, 5000, 200, 20000, 1200,
            3000, 18000, 5000, 12000, 5000, 800, 1500, 20000, 1200, 3000,
            18000, 5000, 12000, 5000, 800, 1500, 4000, 1000, 3000, 5000,
            200, 20000, 1200,
        ]
        grid = {(idx + 1, 16): float(val) for idx, val in enumerate(sample_nums)}  # Col P (16)

        class _Cell:
            def __init__(self, r, c):
                self._r = r
                self._c = c
                self.Font = types.SimpleNamespace(Bold=False)
                self.Rows = types.SimpleNamespace(Count=1)
                self.Columns = types.SimpleNamespace(Count=1)

            def Cells(self, r_off, c_off):
                return _Cell(self._r + r_off - 1, self._c + c_off - 1)

            @property
            def Row(self):
                return self._r

            @property
            def Column(self):
                return self._c

            @property
            def Address(self):
                return f"${_col_index_to_letter(self._c)}${self._r}"

            @property
            def Value(self):
                return grid.get((self._r, self._c))

            @Value.setter
            def Value(self, v):
                grid[(self._r, self._c)] = v

            @property
            def Formula(self):
                return ""

        class _UsedRange:
            Row = 1
            Column = 1
            Address = "$A$1:$S$53"
            Rows = types.SimpleNamespace(Count=53)
            Columns = types.SimpleNamespace(Count=19, AutoFit=lambda: None)

            def Cells(self, r, c):
                return _Cell(r, c)

        class _Sheet:
            Name = "DataSheet"
            Rows = types.SimpleNamespace(Count=1048576)
            UsedRange = _UsedRange()

            def Cells(self, r, c):
                return _Cell(r, c)

            def Columns(self, c):
                return types.SimpleNamespace(AutoFit=lambda: None)

            def Calculate(self):
                pass

        ws = _Sheet()
        wb = types.SimpleNamespace(Name="Sales53.xlsx")
        fake_excel = types.SimpleNamespace(
            Workbooks=types.SimpleNamespace(Count=1),
            ActiveWorkbook=wb,
            ActiveSheet=ws,
            ActiveCell=_Cell(1, 16),
            Selection=_Cell(1, 16),
        )
        fake_pythoncom = types.SimpleNamespace(CoInitialize=lambda: None, CoUninitialize=lambda: None)
        fake_win32com = types.SimpleNamespace(
            client=types.SimpleNamespace(GetActiveObject=lambda prog: fake_excel if "Excel" in prog else None)
        )

        with patch.dict("sys.modules", {"pythoncom": fake_pythoncom, "win32com": fake_win32com, "win32com.client": fake_win32com.client}):
            insp = office_suite({"app": "excel", "action": "inspect_active"})
            self.assertIn("P1=20000", insp)
            self.assertIn("P53=1200", insp)

            # Copy all 3000 entries from col P (16) -> col S (19) keeping P intact
            copy_res = office_suite({
                "app": "excel",
                "action": "filter_copy",
                "source_col": "P",
                "target_col": "S",
                "match_value": "3000",
            })
            self.assertIn("Copied 7 matching cell(s)", copy_res)
            self.assertIn("S1:S7", copy_res)
            for row_i in range(1, 8):
                self.assertEqual(grid[(row_i, 19)], 3000.0)
            self.assertEqual(grid[(3, 16)], 3000.0)

            # Now move all 3000 entries from P -> T (20) with compact_source=True
            move_res = office_suite({
                "app": "excel",
                "action": "filter_move",
                "source_col": "P",
                "target_col": "T",
                "match_value": "3000",
                "compact_source": True,
            })
            self.assertIn("Moved 7 matching cell(s)", move_res)
            self.assertEqual([grid.get((r, 16)) for r in range(1, 47)], [float(x) for x in sample_nums if x != 3000])
            self.assertIsNone(grid.get((47, 16)))

            # Sort column S/U or deduplicate column P -> U
            dedup_res = office_suite({
                "app": "excel",
                "action": "deduplicate",
                "source_col": "P",
                "target_col": "U",
            })
            self.assertIn("Extracted 10 unique values", dedup_res)
            sort_res = office_suite({
                "app": "excel",
                "action": "sort",
                "source_col": "U",
                "sort_order": "desc",
            })
            self.assertIn("Sorted 10 values (descending)", sort_res)
            self.assertEqual(grid[(1, 21)], 20000.0)
            self.assertEqual(grid[(10, 21)], 200.0)

    def test_09_office_run_com_script_and_ast_sandbox(self):
        import types
        from unittest.mock import patch

        grid = {(1, 16): 20000, (2, 16): 1200, (3, 16): 18000}

        class _Cell:
            def __init__(self, r, c):
                self._r, self._c = r, c

            @property
            def Value(self):
                return grid.get((self._r, self._c))

            @Value.setter
            def Value(self, v):
                grid[(self._r, self._c)] = v

        ws = types.SimpleNamespace(Name="Sheet1", Cells=lambda r, c: _Cell(r, c), Calculate=lambda: None)
        wb = types.SimpleNamespace(Name="CustomScript.xlsx")
        fake_excel = types.SimpleNamespace(
            Workbooks=types.SimpleNamespace(Count=1),
            ActiveWorkbook=wb,
            ActiveSheet=ws,
            Selection=None,
            ActiveCell=None,
        )
        fake_pythoncom = types.SimpleNamespace(CoInitialize=lambda: None, CoUninitialize=lambda: None)
        fake_win32com = types.SimpleNamespace(
            client=types.SimpleNamespace(GetActiveObject=lambda prog: fake_excel if "Excel" in prog else None)
        )

        with patch.dict("sys.modules", {"pythoncom": fake_pythoncom, "win32com": fake_win32com, "win32com.client": fake_win32com.client}):
            ok_res = office_suite({
                "app": "excel",
                "action": "run_com_script",
                "script": (
                    "p_col = col_letter_to_index('P')\n"
                    "s_col = col_letter_to_index('S')\n"
                    "out_r = 1\n"
                    "for r in range(1, 4):\n"
                    "    v = ws.Cells(r, p_col).Value\n"
                    "    if v >= 10000:\n"
                    "        ws.Cells(out_r, s_col).Value = v * 2\n"
                    "        out_r += 1\n"
                    "result = out_r - 1\n"
                    "print('done_custom')\n"
                ),
            })
            self.assertIn("Executed Office COM script", ok_res)
            self.assertIn("done_custom", ok_res)
            self.assertIn("Result: 2", ok_res)
            self.assertEqual(grid[(1, 19)], 40000)
            self.assertEqual(grid[(2, 19)], 36000)

            blocked_res = office_suite({
                "app": "excel",
                "action": "run_com_script",
                "script": "import subprocess\nsubprocess.run(['whoami'])",
            })
            self.assertIn("Security Violation", blocked_res)

            blocked_res2 = office_suite({
                "app": "excel",
                "action": "run_com_script",
                "script": "import os\nos.system('calc.exe')",
            })
            self.assertIn("Security Violation", blocked_res2)

    def test_10_excel_compact_blanks_auto_detect_and_full_ops(self):
        import types
        from unittest.mock import patch
        from actions.office_suite import _col_index_to_letter

        sample_nums = [
            20000, 1200, 3000, 18000, 5000, 12000, 5000, 800, 1500, 4000,
            1000, 3000, 5000, 200, 20000, 1200, 3000, 18000, 5000, 12000,
            5000, 800, 1500, 4000, 1000, 3000, 5000, 200, 20000, 1200,
            3000, 18000, 5000, 12000, 5000, 800, 1500, 20000, 1200, 3000,
            18000, 5000, 12000, 5000, 800, 1500, 4000, 1000, 3000, 5000,
            200, 20000, 1200,
        ]
        # Scenario: 3000 was already moved to S leaving blank holes in P, and active cursor sits in S1!
        grid = {(idx + 1, 16): (None if val == 3000 else float(val)) for idx, val in enumerate(sample_nums)}
        for idx in range(1, 8):
            grid[(idx, 19)] = 3000.0
        font_styles = {}
        fill_colors = {}

        class _Cell:
            def __init__(self, r, c):
                self._r, self._c = r, c
                self.Font = font_styles.setdefault((r, c), types.SimpleNamespace(Bold=False))
                self.Interior = fill_colors.setdefault((r, c), types.SimpleNamespace(Color=None))
                self.Rows = types.SimpleNamespace(Count=1)
                self.Columns = types.SimpleNamespace(Count=1)

            def Cells(self, r_off, c_off):
                return _Cell(self._r + r_off - 1, self._c + c_off - 1)

            @property
            def Row(self):
                return self._r

            @property
            def Column(self):
                return self._c

            @property
            def Address(self):
                return f"${_col_index_to_letter(self._c)}${self._r}"

            @property
            def Value(self):
                return grid.get((self._r, self._c))

            @Value.setter
            def Value(self, v):
                grid[(self._r, self._c)] = v

            @property
            def Formula(self):
                return ""

            @Formula.setter
            def Formula(self, f):
                grid[(self._r, self._c)] = 1000 if f.startswith("=SUM") else f

            def Select(self):
                fake_excel.ActiveCell = self
                fake_excel.Selection = self

        class _UsedRange:
            Row = 1
            Column = 1
            Address = "$A$1:$S$53"
            Rows = types.SimpleNamespace(Count=53)
            Columns = types.SimpleNamespace(Count=19, AutoFit=lambda: None)

            def Cells(self, r, c):
                return _Cell(r, c)

        class _Sheet:
            Name = "Sheet1"
            Rows = types.SimpleNamespace(Count=1048576)
            UsedRange = _UsedRange()

            def Cells(self, r, c):
                return _Cell(r, c)

            def Columns(self, c):
                return types.SimpleNamespace(AutoFit=lambda: None)

            def Calculate(self):
                pass

        ws = _Sheet()
        wb = types.SimpleNamespace(Name="GapFix.xlsx")
        fake_excel = types.SimpleNamespace(
            Workbooks=types.SimpleNamespace(Count=1),
            ActiveWorkbook=wb,
            ActiveSheet=ws,
            ActiveCell=_Cell(1, 19),   # Cursor sitting on S1 (NOT P!)
            Selection=_Cell(1, 19),
        )
        fake_pythoncom = types.SimpleNamespace(CoInitialize=lambda: None, CoUninitialize=lambda: None)
        fake_win32com = types.SimpleNamespace(
            client=types.SimpleNamespace(GetActiveObject=lambda prog: fake_excel if "Excel" in prog else None)
        )

        with patch.dict("sys.modules", {"pythoncom": fake_pythoncom, "win32com": fake_win32com, "win32com.client": fake_win32com.client}):
            # 1. User says "remove blanks" WITHOUT specifying source_col -> auto-detects gapped column P!
            comp_res = office_suite({"app": "excel", "action": "remove_blanks"})
            self.assertIn("Compacted blank cells", comp_res)
            self.assertIn("col P -> P1:P46", comp_res)
            self.assertIn("7 blank gap(s) removed", comp_res)
            expected_non_3000 = [float(x) for x in sample_nums if x != 3000]
            self.assertEqual([grid.get((r, 16)) for r in range(1, 47)], expected_non_3000)
            for tail_r in range(47, 54):
                self.assertIsNone(grid.get((tail_r, 16)))

            # 2. filter_move with default compact_source (omitted) automatically leaves NO blank gaps
            move_res = office_suite({
                "app": "excel",
                "action": "filter_move",
                "source_col": "P",
                "target_col": "U",
                "match_value": "1200",
            })
            self.assertIn("no blank gaps", move_res)
            expected_after_1200 = [x for x in expected_non_3000 if x != 1200]
            self.assertEqual([grid.get((r, 16)) for r in range(1, len(expected_after_1200) + 1)], expected_after_1200)

            # 3. replace + format_cells + fill_formula + split/merge + auto_sum(source_col)
            rep_res = office_suite({
                "app": "excel",
                "action": "replace",
                "source_col": "S",
                "match_value": "3000",
                "content": "3500",
            })
            self.assertIn("Replaced 7 cell(s)", rep_res)
            self.assertEqual(grid[(1, 19)], 3500.0)

            fmt_res = office_suite({
                "app": "excel",
                "action": "format_cells",
                "source_col": "S",
                "color": "yellow",
                "bold": True,
            })
            self.assertIn("Styled 7 cell(s)", fmt_res)
            self.assertTrue(font_styles[(1, 19)].Bold)
            self.assertIsNotNone(fill_colors[(1, 19)].Color)

            sum_res = office_suite({"app": "excel", "action": "auto_sum", "source_col": "S"})
            self.assertIn("SUM(S1:S7)", sum_res)

    def test_11_nexa_office_mcp_and_ppt_master_skill(self):
        from actions.nexa_office_mcp import nexa_office_mcp
        from actions.skill_runner import nexa_skill
        from core.nexa_office_mcp import NexaOfficeMCPEngine

        engine = NexaOfficeMCPEngine.get_instance()
        excel_pool = engine._pool_for("excel")
        word_pool = engine._pool_for("word")
        self.assertGreaterEqual(len(excel_pool), 100, f"Excel tools load errors: {engine._load_errors}")
        self.assertGreaterEqual(len(word_pool), 150, f"Word tools load errors: {engine._load_errors}")

        search_pivot = nexa_office_mcp({"action": "search", "suite": "excel", "query": "pivot"})
        self.assertIn("create_pivot_table", search_pivot)

        search_word = nexa_office_mcp({"action": "search", "suite": "word", "query": "live_insert"})
        self.assertIn("live_insert", search_word)

        info_res = nexa_office_mcp({"action": "info", "suite": "excel", "tool_name": "create_pivot_table"})
        self.assertIn("Signature: create_pivot_table", info_res)

        skills_list = nexa_skill({"action": "list", "query": "ppt"})
        self.assertIn("ppt_master", skills_list)

        ppt_guide = nexa_skill({"action": "read", "skill_name": "ppt_master"})
        self.assertIn("NEXA PPT Master Skill", ppt_guide)
        self.assertIn("svg_to_pptx.py", ppt_guide)


if __name__ == "__main__":
    unittest.main()
