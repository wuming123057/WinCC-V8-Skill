---
name: wincc-schema-builder
description: Translates an explicitly reviewed and exported CAD layout (confirmed_layout.json) into a WinCC Graphics Designer Schema 1 manifest for offline validation and separately approved execution through wincc-engineering.
---

# wincc-schema-builder

Translates explicitly reviewed and exported CAD equipment layouts (`confirmed_layout.json` from `wincc-cad-parser` / `editor.html`) into Siemens WinCC Graphics Designer Schema 1 manifests for offline validation. Any live drawing is a separate `wincc-engineering` operation and requires its own target-picture review and execution approval.

## Trigger Scenarios (confirmation required)
- A CAD layout is awaiting review, and the user explicitly confirms they reviewed it and exported the result:
  - "继续生成"
  - "已确认，开始画图"
- The user provides an accessible `confirmed_layout.json` and explicitly states it has been reviewed and exported, even if the review happened before this conversation.

Do not treat "生成 WinCC 画面" or "按照 confirmed_layout.json 生成" alone as confirmation. If the exported file is not attached or available at a supplied path, stop and request it. A draft layout is not a confirmed layout.

## Execution Logic

1. **Verify the confirmation artifact**:
   Use only the accessible `confirmed_layout.json` that the user explicitly says they reviewed and exported. Do not substitute `draft_layout.json`, infer approval from a general drawing request, or continue if the file is missing.

2. **Coordinate & Type Transformation**:
   - Inverts the vertical axis: CAD origin is bottom-left (Y-up), while WinCC Graphics Designer origin is top-left (Y-down).
   - Fits the CAD bounds into the target WinCC canvas (e.g. 1920x1080 Full HD).
   - Maps equipment types (`Pump`, `Valve`, `Motor`, `Tank`, `Sensor`) to WinCC standard HMIObjects (`HMICircle`, `HMIButton`, `HMIRectangle`, etc.) with configured sizes and colors.

3. **Generate and validate the Schema 1 manifest offline**:
   Generates a manifest adhering to `wincc-engineering` standards and validates its structure. `Invoke-WinCCAutoDraw.ps1 -ValidateOnly` is an offline manifest-generation/validation path; it does not perform live picture edits.

4. **Separate live drawing from layout confirmation**:
   Report the manifest and target picture for review. Approval of the CAD layout is not approval to modify a WinCC picture. If live drawing is requested, follow `wincc-engineering`'s target confirmation, validation, operator review and explicit execution approval workflow. Do not claim `Invoke-WinCCAutoDraw.ps1` directly performs live drawing; it does not pass the required `-ConfirmedPictureName` to the engineering executor.

Offline validation example:
   ```powershell
   powershell.exe -NoProfile -File .\wincc-schema-builder\scripts\Invoke-WinCCAutoDraw.ps1 `
     -ConfirmedLayout ".\confirmed_layout.json" -TargetPicture "ProcessOverview.pdl" -ValidateOnly
   ```
