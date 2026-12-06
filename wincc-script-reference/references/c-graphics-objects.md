# ANSI-C: Picture-Object Functions

**Evidence**: manual-confirmed, V8.1 09/2024, physical PDF pages. Typed tag functions are in [c-tag-io.md](c-tag-io.md); action skeleton, CrossReference sections and triggers are in [code-recipes.md](code-recipes.md#runtime-ansi-c). Any function: `read_manual.py --cfunc <name>` for the signature and pages, then read the page and its example page. The detailed rows below were read from the pages; the family lists after them come from the extracted table [c-functions.tsv](c-functions.tsv).

## Where these functions live (pp. 1149-1150, 1357-1358)

- **Standard functions** (pp. 1149-1356) are shipped as editable C source in groups Alarm, Graphics, Options, Report, TagLog, WinCC, Windows, plus obsolete control functions; `OpenPicture` is one (p. 1165). You can modify them and add your own.
- **Internal functions** (pp. 1357-1950) cannot be changed or created. Groups: `allocate` (`SysMalloc`, `SysFree`), `c_bib` (standard C library), `graphics` (read and set properties of graphic objects), `tag` (read and write tags), `wincc` (language, deactivate Runtime, exit WinCC). The property functions below are internal graphics functions.

## lpszPictureName (p. 1149)

In an action configured on a property or on a mouse-click event, WinCC supplies the picture name as `lpszPictureName`:

```text
<BASE PICTURE>.<PICTURE WINDOW>:<PICTURE>. ... .<PICTURE WINDOW>:<PICTURE>
```

Base and picture names carry no `.PDL`. The path identifies the picture, so a picture opened several times can be addressed by its window. **Do not change the text of `lpszPictureName`, not even with `strcat`.** Pass it as a variable. The manual's `SetPropBOOL` example (p. 2013) writes it as the string literal `"lpszPictureName"`, which is not the variable; do not copy that.

## Property functions

All take the picture name and object name first. Return types as printed on the pages:

| Function | Signature | Notes | Page, example |
|---|---|---|---|
| `GetHeight` | `long int GetHeight(LPCTSTR lpszPictureName, LPCTSTR lpszObjectName)` | Height of the rectangle framing the object. `lpszObjectName = NULL` addresses the whole picture | 1503-1504, ex. 1960 |
| `SetHeight` | `BOOL SetHeight(LPCTSTR lpszPictureName, LPCTSTR lpszObjectName, long int lHeight)` | TRUE = completed without error. `NULL` object name = whole picture | 1688-1689, ex. 2008 |
| `GetLeft` | `long int GetLeft(LPCTSTR lpszPictureName, LPCTSTR lpszObjectName)` | X of the upper-left corner of the framing rectangle | 1504, ex. 1962 |
| `GetVisible` | `BOOL GetVisible(LPCTSTR lpszPictureName, LPCTSTR lpszObjectName)` | TRUE = displayed. `NULL` = whole picture | 1589, ex. 1998 |
| `SetVisible` | `BOOL SetVisible(LPCTSTR lpszPictureName, LPCTSTR lpszObjectName, BOOL bVisible)` | | 1774 |
| `SetOperation` | `BOOL SetOperation(LPCTSTR lpszPictureName, LPCTSTR lpszObjectName, BOOL bOperation)` | Controls whether the object can be operated | 1763 |
| `GetText` | `char* GetText(LPCTSTR lpszPictureName, LPCTSTR lpszObjectName)` | For static text, check box, radio box. **Check the returned pointer for `NULL`** | 1496 |
| `SetText` | `BOOL SetText(LPCTSTR lpszPictureName, LPCTSTR lpszObjectName, char* szText)` | For check and radio boxes call `SetIndex` first to select the element | 1683, ex. 2024 |
| `SetBackColor` | `BOOL SetBackColor(LPCTSTR lpszPictureName, LPCTSTR lpszObjectName, long int lBackColor)` | Colour as a numeric value | 1638 |
| `SetPictureName` | `BOOL SetPictureName(LPCTSTR lpszPictureName, LPCTSTR lpszObjectName, char* szPictureName)` | `lpszObjectName` is the picture window or graphic object; `szPictureName` the picture to show | 1767 |
| `GetPropBOOL` | `BOOL GetPropBOOL(LPCTSTR lpszPictureName, LPCTSTR lpszObjectName, LPCTSTR lpszPropertyName)` | For properties without a dedicated function | 1606-1607, ex. 1971 |
| `GetPropChar` | `char* GetPropChar(LPCTSTR lpszPictureName, LPCTSTR lpszObjectName, LPCTSTR lpszPropertyName)` | **Check for `NULL`** | 1607 |
| `SetPropBOOL` | `BOOL SetPropBOOL(LPCTSTR lpszPictureName, LPCTSTR lpszObjectName, LPCTSTR lpszPropertyName, BOOL bValue)` | `NULL` object name when the picture object is meant | 1791, ex. 2013 |
| `SetPropChar` | `BOOL SetPropChar(LPCTSTR lpszPictureName, LPCTSTR lpszObjectName, LPCTSTR lpszPropertyName, char* szValue)` | `NULL` object name for the picture object | 1792, ex. 2013 |
| `OpenPicture` | `void OpenPicture(Picture PictureName)` | Changes the base picture. With a server prefix the change occurs in a picture window; see the page for nested prefixed windows | 1165 |

`SetLeft`, `GetTop`, `SetTop`, `GetWidth` and `SetWidth` have the exact same shape as `GetHeight`/`SetHeight`: `long int GetTop(LPCTSTR lpszPictureName, LPCTSTR lpszObjectName)` (p. 1511), `BOOL SetLeft(LPCTSTR lpszPictureName, LPCTSTR lpszObjectName, long int lLeft)` (p. 1689, example p. 2009), `BOOL SetTop(..., long int lTop)` (p. 1699), `long int GetWidth(...)` (p. 1512), `BOOL SetWidth(..., long int lWidth)` (p. 1700).

## Function families (all internal graphics functions)

Of the 216 functions in these groups, 208 take `(LPCTSTR lpszPictureName, LPCTSTR lpszObjectName[, value])`; the Get form returns the value and the Set form returns `BOOL`. The exceptions only open or store pictures: `Get_Focus()`, `ClosePopup`, `OpenHomePicture`, `OpenNextPicture`, `OpenPrevPicture`, `OpenScreeninPopup`, `OpenStoredPicture`, `StorePicture`. Names follow `Get<Property>` / `Set<Property>`; the group is the manual's own heading. Page = where the function is described.

| Group | Functions (Get page / Set page where both exist) |
|---|---|
| **Geometry** | `Left`, `Top`, `Width`, `Height`, `Radius`, `RadiusWidth`, `RadiusHeight`, `RotationAngle`, `StartAngle`, `EndAngle`, `RoundCornerWidth`, `RoundCornerHeight`, `PointCount`, `BoxCount`, `Direction`, `ActualPointLeft`, `ActualPointTop`, `ReferenceRotationLeft`, `ReferenceRotationTop`, `ZeroPoint`, plus read-only `GetGrid`, `GetGridWidth`, `GetGridHeight` (Get pp. 1498-1513, Set pp. 1684-1701) |
| **Color** | `BackColor` (`2`, `3` variants), `BackColorTop`, `BackColorBottom`, `ForeColor`, `BorderColor`, `BorderBackColor`, `BorderColorTop`, `BorderColorBottom`, `FillColor`, `ButtonColor`, `ColorTop`, `ColorBottom`, `ScaleColor`, `SelBGColor`, `SelTextColor`, `UnselBGColor`, `UnselTextColor`, `TrendColor`, `ItemBorderColor`, `ItemBorderBackColor` (Get pp. 1460-1477, Set pp. 1638-1660) |
| **Fill** | `Filling`, `FillingIndex` (Get pp. 1478-1479, Set pp. 1661-1662) |
| **Flash** | `FlashBackColor`, `FlashBorderColor`, `FlashForeColor` (BOOL); `FlashRateBackColor`, `FlashRateBorderColor`, `FlashRateForeColor`; `BackFlashColorOn/Off`, `BorderFlashColorOn/Off`, `ForeFlashColorOn/Off` (Get pp. 1480-1488, Set pp. 1663-1673) |
| **Font and text** | `Text`, `FontName`, `FontSize`, `FontBold`, `FontItalic`, `FontUnderline`, `AlignmentLeft`, `AlignmentTop`, `Orientation` (Get pp. 1490-1496, Set pp. 1675-1682) |
| **State** | `Index`; picture references for flash and base pictures (Get pp. 1609-1617, Set pp. 1796-1802). `SetIndex` selects the element of a check or radio box before `SetText` |
| **Pictures** | `PictureUp`, `PictureDown`, `PictureDeactivated`, transparency and transparent-colour variants (Get pp. 1594-1605, Set pp. 1780-1789) |
| **Focus** | `Get_Focus()` (returns `char*`, p. 1489) and `Set_Focus(lpszPictureName, lpszObjectName)` (p. 1674) |

Value types of the `Set...` functions are `long int` for numbers and colours, `BOOL` for flags, `char*` for text and names. For the exact parameter names and the example page of any function: `read_manual.py --cfunc <name>` (table [c-functions.tsv](c-functions.tsv), 773 functions, `--section Geometry|Color|Font|tag|Alarm|...`).

Notes:
- Colours and other numeric properties are plain `long int` values. The `SetBackColor` page says only "numeric value", and no RGB macro for C is described on the pages read; take the number from the property's own page or an example.
- `GetForecolorDisabled`, `SetForecolorDisabled` and `...Shadow` have no printed return type on their pages; read the page.

The property name for `GetProp...`/`SetProp...` is passed as a string. The manual's examples use `"Visible"` (SetPropBOOL) and `"ToolTipText"` (SetPropChar); confirm any other name on that property's page (`--api <Property> --area vba-reference`).

## Usage pattern (from the manual's examples)

```c
{
long lHeight;
lHeight = GetHeight(lpszPictureName, "WinCCLogo");   // GetHeight example, p. 1960
SetHeight(lpszPictureName, "WinCCLogo", 100);        // SetHeight example, p. 2008
}
```

Return value rules:
- `BOOL` setters return TRUE when the call completed without an error; FALSE means an error. That is a function result, not Runtime proof.
- A `Get...` that returns a pointer can return `NULL`; test it before use (pp. 1496, 1607).

## Traps

- The `SetPropBOOL` example (p. 2013) is internally inconsistent: it calls `SetPropBOOL("lpszPictureName","EAFeld1","Visible",TRUE)` but its parameter list is headed "SetVisible function" and names the object `IOField1`. Rely on the syntax line, not the example prose.
- The calls address objects by name in a named picture, so renaming either breaks them. Keep names in the action's CrossReference declaration sections (see code-recipes.md).
- Use `GetTag...`/`SetTag...` for tags, not the property functions. A picture property that should follow a tag can instead be made dynamic through a tag connection or script dynamic (grafexe-bridge.md).
