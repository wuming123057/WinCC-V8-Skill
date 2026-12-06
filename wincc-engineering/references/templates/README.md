# WinCC Engineering Manifest Templates

Production-ready, pre-validated JSON manifest templates for Siemens SIMATIC WinCC V8 Graphics Designer COM automation.

## Available Templates

| Template | Schema | Operation | Target Object | Core Features |
|---|---|---|---|---|
| [`manifest-schema1-picture-window.json`](./manifest-schema1-picture-window.json) | 1 | `create` | `HMIPictureWindow` | Industrial picture window with relative `PictureName`, `TagPrefix` for faceplate indirect addressing, `Caption`, `ScrollBars`, and dimensions (Manual p. 2984, example `VBA675`) |
| [`manifest-schema2-navigation-button.json`](./manifest-schema2-navigation-button.json) | 2 | `setEvent` | `HMIButton` | Navigation mouse click actions via VBScript (`HMIRuntime.BaseScreenName`) and ANSI-C (`OpenPicture`) |
| [`manifest-schema3-dynamics.json`](./manifest-schema3-dynamics.json) | 3 | `setDynamic`, `setDirectConnection` | `HMIBar`, `HMIRectangle`, `HMIButton` | Tag cyclic binding (`hmiVariableCycleType`), dynamic VBS evaluation with `standardCycle`, and property-to-property direct connection on click |

## Usage Workflow

1. Copy the appropriate template for your task.
2. Edit target `picture.name`, object names, and property values.
3. Validate offline before executing:
   ```powershell
   powershell.exe -NoProfile -ExecutionPolicy Bypass -STA -File ".\wincc-engineering\scripts\New-WinCCGrafexeObject.ps1" `
       -ManifestPath ".\your-plan.json" -ValidateOnly
   ```
4. For Schema 2 and 3, execute read-only preflight on the live editor, review report, and execute with operator confirmation.
