---
name: wincc-cad-parser
description: Extract CAD equipment blocks and tag texts from AutoCAD .dxf files into draft_layout.json, bind to interactive editor.html for operator visual confirmation, and pause for operator approval before generating WinCC screens.
---

# wincc-cad-parser

Extracts equipment outlines, block references (pumps, valves, motors, tanks, sensors), and tag texts from AutoCAD `.dxf` drawings. Generates an interactive visual layout (`editor.html` and `draft_layout.json`) allowing operators to inspect and adjust positions before WinCC picture generation.

## Trigger Scenarios
- The user provides an AutoCAD `.dxf` drawing path.
- The user asks to convert CAD P&ID or process drawings into a WinCC screen outline.
- The user says: "解析这个 CAD 图纸", "从 DXF 提取设备轮廓", "把这个图转成 WinCC 画面".

## Execution Workflow

1. **Run Parser**:
   Execute `parse_dxf.py` via `uv` or Python:
   ```bash
   uv run --with ezdxf python .\wincc-cad-parser\scripts\parse_dxf.py --dxf "C:\Path\To\drawing.dxf" --output-dir "C:\Path\To\OutputDir"
   ```

2. **Generated Artifacts**:
   - `draft_layout.json`: Contains bounding box, block equipment list (ID, name, classified type, X/Y coordinates, rotation, tag name), and text annotations.
   - `editor.html`: A self-contained, zero-dependency HTML5 canvas visualizer pre-populated with `draft_layout.json`.

3. **Mandatory AI Suspension Response**:
   > [!IMPORTANT]
   > After successfully executing the script and generating `draft_layout.json` and `editor.html`, **the AI MUST output the exact mandatory response phrase below and stop to wait for user confirmation**:
   >
   > **“CAD 轮廓已提取完毕，请在本地打开 editor.html 进行大体轮廓确认。细小错漏无需在此修改，确认大体位置和设备类型无误后，请点击导出并回复我‘继续生成’。”**
   >
   > Do NOT proceed to generate WinCC objects immediately. Wait until the user confirms (e.g. replies "继续生成" or "已确认").

4. **Confirmation boundary**:
   - The parse request and the later approval are separate stages. A request to parse/convert a DXF, or a broad request such as "生成 WinCC 画面", is not approval to create WinCC objects.
   - Continue to `wincc-schema-builder` only after the user has reviewed the layout, explicitly confirmed it, exported `confirmed_layout.json`, and made that exported file accessible by providing its path or attaching it.
   - A reply such as "继续生成" is sufficient only in the pending review flow above and only when the corresponding exported file is accessible. If the file is absent or only `draft_layout.json` is available, stop and request the exported confirmation file.
   - Confirmation of the CAD layout permits manifest generation and offline validation only. Live WinCC changes require the separate target-picture review and execution approval in `wincc-engineering`.
