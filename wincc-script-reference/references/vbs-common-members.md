# Runtime VBS: Common Properties and Methods

**Evidence**: manual-confirmed from the VBS reference (pp. 363-1017, physical PDF pages). Types and access are shown only where the page states them; an empty cell means the page gives none, not that the member has no type. Lookup for any other member: `read_manual.py --member <name> [--kind property|method|attribute]`, which also matches by object type (`--member Circle`). The full table is [vbs-members.tsv](vbs-members.tsv) (1,433 rows). Object access and addressing: [vbs-runtime-objects.md](vbs-runtime-objects.md). Which member to use and what it returns: [vbs-common-members.md](vbs-common-members.md).

## How the member table is organised

- **property** and **method** rows are VBS object-model members. **attribute** rows are the separate per-control descriptions (WinCC AlarmControl, trend and table controls, and others), where the page says the attribute "can be assigned dynamic properties by means of the name X". There are 724 of them; the same name can appear as both a property and an attribute (for example `BackColor`, pp. 389 and 390). Prefer the property row for a standard object.
- `applies_to` is the object-type list printed under "See also". Empty means the page lists none or lists it on a neighbouring page; it does not mean "all objects". `ScreenItem Object` there means the property is a general ScreenItem property.
- A property reachable on one object type may be missing on another. For example rectangle and rounded rectangle share `HMIRectangle` in the object model, so guard type-specific properties with `On Error Resume Next` (p. 195).
- Booleans are `True`/`False` (`VARIANT_BOOL`/`BOOLEAN`). Colours are RGB values: `objScreen.BackColor = RGB(255, 0, 0)` (VBS70, p. 390).

## Position, size and state

| Member | Type / access | Meaning | Page |
|---|---|---|---|
| `Left`, `Top` | LONG, read/write | X and Y in pixels from the picture's top-left corner to the enclosing rectangle's top-left corner | 590, 799 |
| `Width`, `Height` | LONG, `Height` read/write | Size in pixels | 869, 551 |
| `Visible` | VARIANT_BOOL, read/write | TRUE = visible. Also on a `Layer` | 867 |
| `Enabled` | BOOLEAN, read/write | TRUE = operation allowed. Also on a `Screen` | 503 |
| `Layer` | read-only | Layer of the picture that holds the object (see vbs-runtime-objects.md) | 572 |
| `ObjectName` | STRING, read-only | Object name; for a picture, the picture name | 635 |
| `Name` | STRING, read-only | Name of a layer or tag object | 631 |
| `Parent` | object | Superordinate object | 655 |
| `Type` | STRING, read-only | VBS type identifier, for example `HMIRectangle` (`--type`) | 829 |

## Colour, line and fill

| Member | Type / access | Meaning | Page |
|---|---|---|---|
| `BackColor` | RGB | Background colour. With a fill pattern it is hidden when the fill style is "transparent" | 390 |
| `ForeColor` | LONG, read/write | Colour of the font for the text in the object | 539 |
| `BorderColor` | LONG, read/write | Line colour | 431 |
| `BorderBackColor` | LONG, read/write | Background colour of the line; visible only when `BorderWidth` > 0 | 431 |
| `BorderWidth` | | Line weight in pixels | 433 |
| `BorderStyle` | | Line style | 433 |
| `FillColor` | LONG, read/write | Fill pattern colour | 517 |
| `FillStyle` | LONG, read/write | Fill pattern (the manual's example sets `131075` together with a `FillColor`, VBS122) | 520 |
| `Filling` | BOOLEAN, read/write | TRUE when an object with closed border lines can be filled | 518 |
| `FillingIndex` | | Fill level as a percentage of the object height | 519 |

## Flashing

| Member | Type / access | Meaning | Page |
|---|---|---|---|
| `FlashBackColor`, `FlashBorderColor`, `FlashForeColor` | BOOLEAN, read/write | TRUE when flashing of background, line, or text colour is on | 526 |
| `FlashRateBackColor`, `FlashRateBorderColor`, `FlashRateForeColor` | | Flash frequency for that colour | 529-531 |

## Text and font

| Member | Meaning | Page |
|---|---|---|
| `Text` | Labelling of an object (static text, button, check box, radio box) | 743 |
| `ToolTipText` | Tooltip text shown when the mouse is over the object | 797 |
| `FontName`, `FontSize` | Font name; size in points | 537, 538 |
| `FontBold`, `FontItalic`, `FontUnderline` | Font style. `FontUnderline` is BOOLEAN, read/write | 536, 539 |
| `Orientation` | BOOLEAN, read/write. TRUE = text displayed horizontally | 651 |
| `AlignmentLeft`, `AlignmentTop` | Horizontal and vertical alignment of the text | 372-373 |

## Shape and operation

| Member | Meaning | Page, applies to |
|---|---|---|
| `Radius` | Radius in pixels | 677: Pie segment, Circular arc, Circle |
| `RadiusWidth`, `RadiusHeight` | Horizontal and vertical radius in pixels (0 to 5000) | 678: Ellipse, Ellipse arc, Ellipse segment |
| `Toggle` | BOOLEAN, read/write. TRUE = (round) button locks after operation | 780: Round button |
| `Pressed` | BOOLEAN, read/write. TRUE = button pressed | 673: Round button |
| `OutputValue` | Default value to display, or the value returned | 653 |
| `OperationMessage` | BOOLEAN, read/write. TRUE = a message is output on successful operation | 640: Slider, Text list, Radio box, Check box, I/O field |
| `PasswordLevel` | Authorization needed to operate | 657 |
| `BitNumber` | Bit whose change triggers a value change | 421: Text list |
| `Process` | Presetting of the value to display | 674: Slider, Radio box, Check box, Bar |
| `Index` | Number (0 to 63) of the field whose text is to be defined (check box, option group) | 562 |

## Picture window and picture

| Member | Meaning | Page |
|---|---|---|
| `ScreenName` | Picture shown in a picture window, or its name. Pass the name without `.PDL` (manual); a picture in a `GraCS` subfolder is `folder\Name` relative to GraCS (operator-stated, not in the manual's examples) | 694 |
| `TagPrefix` | Tag prefix for all tags in the picture window; takes effect when the picture is reloaded; not available for controls | 740 |
| `Zoom` | Zoom factor of a picture or picture window | 884 |
| `ScreenItems` | Property that returns the `ScreenItems` list of a picture | 695 |

## Runtime and tag objects

| Member | Type / access | Page |
|---|---|---|
| `HMIRuntime.Language` | INTEGER, read/write; LCID | 570 |
| `Project.Path`, `Project.Name` | | 658, 631 |
| `Tag.LastError` | LONG, read-only | 570 |
| `Tag.ErrorDescription` | STRING, read-only | 509 |
| `Tag.QualityCode` | SHORT, read-only | 676 |
| `Tag.TimeStamp` | DATE, read-only | 773 |

Tag semantics (when `LastError` is valid, reading back after writes): [vbs-tag-io.md](vbs-tag-io.md).

## Methods

| Method | Applies to | What it does | Page |
|---|---|---|---|
| `Item` | `Screens`, `Layers`, `Tags` and other lists | Gets an element by index or name. For `Tags` there is no index or count | 956 |
| `Activate` | `Screen`, `ScreenItem` | Sets the focus. Not during a ButtonDown event | 887 |
| `Refresh` | `Screens`, `Screen` | Redraws all visible pictures, or one picture | 978 |
| `Read` / `Write` | `Tag`, `TagSet` | Read or write tags; see vbs-tag-io.md | 973, 1010 |
| `Add` / `Remove` / `RemoveAll` | `TagSet`, `DataSet` | Add or remove entries | 889, 979, 984 |
| `CreateTagSet` | `Tags` | Creates a `TagSet` | 894 |
| `Create` | `Alarms` | Creates an alarm | 893 |
| `Restore` / `Remove` | `Logging`, `AlarmLogs`, `DataLogs` | Reconnect or delete swapped archive segments | 986, 979 |
| `Trace` | `HMIRuntime` | Writes to the diagnostics window | 1007 |
| `Stop` | `HMIRuntime` | Ends Runtime | 1007 |

## Traps

- **Property availability is per object type.** A property found by `--member` for a Circle may not exist on a Rectangle; read the `applies_to` list and the object-type page (`--type`).
- **Control attributes via `.object`.** For ActiveX controls and OLE objects, own properties are reached through `.object`; where a name also exists on `ScreenItem`, the `ScreenItem` property wins (p. 157). The `Activate` attribute of a message control is addressed through `Object` to tell it apart from the `Activate` method (p. 365).
- **Descriptions begin with a lost first letter on some pages** (the PDF text layer drops a drop-cap), so a summary such as "witches an object visible" is "Switches ...". Read the page for exact wording.
- **Types the page omits stay unconfirmed.** Do not assume LONG for a missing type; read the example or the object-type page.
