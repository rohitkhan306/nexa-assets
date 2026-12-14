# NEXA Microsoft Office Suite (microsoft-office)

Complete Microsoft Office automation modules for **NEXA AI Desktop** (Excel, Word, PowerPoint):

- ctions/office_suite.py — Live active COM control for Excel, Word, and PowerPoint (inspect_active, uto_sum, ilter_copy, ilter_move, compact / emove_blanks, delete_matching, eplace, sort, deduplicate, ill_formula, split_column, merge_columns, ormat_cells, un_com_script, and document generators).
- core/nexa_office_mcp.py & ctions/nexa_office_mcp.py — Unified in-process NEXA Office Engine exposing 152 Excel tools (Pivot Tables, Slicers, VBA, Named Ranges, Snapshot Undo/Diff) and 206 Word tools (Live Open-Doc Editing, Tracked Changes, Comments, Mail Merge, Native Ctrl+Z Undo).
- core/nexa_office_suite/ — Bundled excel_mcp and word_document_server runtime packages.
- skills/ppt_master/ & ctions/skill_runner.py — Modular ppt_master skill for converting PDF/DOCX/URLs/Markdown into DrawingML editable .pptx decks.
- 	ests/test_office_suite_advanced.py — Automated verification test suite.
