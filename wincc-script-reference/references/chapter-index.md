# Chapter & Topic Index (WinCC V8.1 Scripting Manual)

## Chapter Index

| # | Chapter | Main use |
|---|---|---|
| [ch01](../chapters/ch01-vbs-overview.md) | VBS overview and procedures/actions | Runtime VBS mental model |
| [ch02](../chapters/ch02-vbs-use.md) | Using VBS in WinCC | Runtime applications and language boundaries |
| [ch03](../chapters/ch03-vbs-modules-procedures.md) | Modules and procedures | Reuse and module loading |
| [ch04](../chapters/ch04-vbs-actions.md) | VBS actions | Triggered work |
| [ch05](../chapters/ch05-vbs-reuse.md) | Reuse across projects | Scope and deployment |
| [ch06](../chapters/ch06-vbs-crossreference.md) | CrossReference | Tag/picture traceability |
| [ch07](../chapters/ch07-vbs-global-tags.md) | Global tags | Runtime isolation and synchronization |
| [ch08](../chapters/ch08-vbs-editors.md) | VBScript editors | Global Script and Graphics Designer |
| [ch09](../chapters/ch09-vbs-procedures.md) | Creating/editing procedures | Procedure authoring |
| [ch10](../chapters/ch10-vbs-actions-authoring.md) | Creating/editing actions | Action authoring and triggers |
| [ch11](../chapters/ch11-vbs-runtime-startup.md) | Activating global actions | Runtime startup behavior |
| [ch12](../chapters/ch12-vbs-channel-methods.md) | Channel methods | OPC UA/SINUMERIK channel access |
| [ch13](../chapters/ch13-vbs-diagnostics.md) | VBS diagnostics | Runtime tracing and debugging |
| [ch14](../chapters/ch14-vbs-printing.md) | Printing VBScripts | Configuration documentation |
| [ch15](../chapters/ch15-vbs-reference.md) | VBS object/API reference | Object-model lookup, manual pp. 128–1020 |
| [ch16](../chapters/ch16-vbs-examples.md) | VBS examples | Runtime recipes, manual pp. 1021–1063 |
| [ch17](../chapters/ch17-vbscript-basics.md) | VBScript basics | Language reference boundary |
| [ch18](../chapters/ch18-c-overview.md) | ANSI-C overview | Functions/actions model |
| [ch19](../chapters/ch19-c-function-types.md) | C function/action types | Project/standard/internal/local/global |
| [ch20](../chapters/ch20-c-project-functions.md) | Project functions | Project-scoped reusable C |
| [ch21](../chapters/ch21-c-standard-functions.md) | Standard functions | Installed shared C functions |
| [ch22](../chapters/ch22-c-internal-functions.md) | Internal functions | Built-in, non-editable C functions |
| [ch23](../chapters/ch23-c-local-actions.md) | Local actions | Single-computer actions |
| [ch24](../chapters/ch24-c-global-actions.md) | Global actions | Project-wide actions |
| [ch25](../chapters/ch25-c-runtime-startup.md) | Global Script Runtime startup | Enabling action execution |
| [ch26](../chapters/ch26-c-global-tags-dll.md) | Global C tags and DLLs | Shared C state and external functions |
| [ch27](../chapters/ch27-c-editor.md) | Global Script C editor | Editing and compile workflow |
| [ch28](../chapters/ch28-c-functions.md) | Creating/editing C functions | Reusable function authoring |
| [ch29](../chapters/ch29-c-actions.md) | Creating/editing C actions | Action lifecycle and coding rules |
| [ch30](../chapters/ch30-c-runtime-diagnostics.md) | C Runtime behavior/diagnostics | GSC Runtime, Diagnose, apdiag |
| [ch31](../chapters/ch31-c-api-reference.md) | ANSI-C function reference | Function catalog, manual pp. 1149–2064 |
| [ch32](../chapters/ch32-vba-overview.md) | VBA overview | Configuration automation |
| [ch33](../chapters/ch33-vba-scope.md) | VBA scope and organization | Global/project/picture code |
| [ch34](../chapters/ch34-vba-graphics-designer.md) | VBA in Graphics Designer | Pictures, objects, dynamics, events |
| [ch35](../chapters/ch35-vba-configuration-studio.md) | VBA in Configuration Studio | Editor automation |
| [ch36](../chapters/ch36-vba-addins.md) | AddIns | DLL-backed extensions |
| [ch37](../chapters/ch37-vba-api-reference.md) | VBA object model reference | Graphics Designer API, manual pp. 2217–3212 |
| [ch38](../chapters/ch38-vba-other-editors.md) | VBA in other editors | Tag/Alarm/Logging/Text Library, pp. 3213–3308 |

## Topic Index
- **AddAction / Actions / SourceCode / Compiled / Prototype** → [VBA event actions](./vba-event-actions.md), ch37
- **Actions and triggers** → ch04, ch10, ch23, ch24, ch29
- **ANSI-C API** → ch31
- **GetTag / SetTag / asynchronous / synchronous / status** → [ANSI-C tag I/O](./c-tag-io.md), ch31
- **CrossReference** → ch06, ch29
- **Diagnostics/debugging** → ch13, ch30
- **DLLs** → ch26, ch36
- **Global tags/state** → ch07, ch26
- **Graphics Designer** → ch08, ch34, ch37
- **Mouse click / left button down / left button up / EventType** → [VBA event actions](./vba-event-actions.md), ch34, ch37
- **Modules/procedures/functions** → ch03, ch09, ch19, ch20, ch28
- **Runtime startup** → ch11, ch25
- **VBA** → ch32–ch38; members and events: [VBA members guide](./vba-members-guide.md); tags, logging, texts, alarms: [VBA in other editors](./vba-other-editors.md)
- **VBS object model** → ch15, [Runtime VBS objects](./vbs-runtime-objects.md), [common VBS members](./vbs-common-members.md)
- **Tag.Write / TagSet.Write / LastError** → [VBS tag I/O](./vbs-tag-io.md), ch15
- **Examples** → ch16, `read_manual.py --example`
