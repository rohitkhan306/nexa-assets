# NEXA Adobe Creative Suite (dobe-creative)

Complete Adobe Illustrator & Adobe Photoshop automation modules for **NEXA AI Desktop**:

- ctions/adobe_illustrator.py & ctions/adobe_photoshop.py — Live screen mentoring, Windows COM/ExtendScript JSX execution, keyboard/mouse UI targeting.
- core/nexa_adobe_mcp.py & ctions/nexa_adobe_mcp.py — Unified stdio JSON-RPC client exposing **66 Adobe Illustrator tools** (vector shapes, preflight, contrast check, crop marks, overprint/separations, editable SVG import, swatches, design tokens) and **128 Adobe Photoshop tools** (layers, masks, sticker outline, passport photo, frequency separation, dodge & burn, sky blend, generative fill, remove background).
- core/nexa_adobe_suite/ — Rebranded & standalone compiled (dist/bundle.cjs) 
exa-illustrator-engine and 
exa-photoshop-engine + uxp-plugin/.
- skills/photoshop_recipes/ & skills/photoshop_remove_background/ — Modular Photoshop routing skills.
- 	ests/test_adobe_illustrator.py — Automated verification test suite.
