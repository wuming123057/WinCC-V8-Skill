# VBA in Other WinCC Editors (HMIGO): Tags, Tag Logging, Text Library, Alarm Logging

**Evidence**: manual-confirmed, extracted from pp. 3213-3308 into [vba-editor-functions.tsv](vba-editor-functions.tsv) (38 functions), [vba-editor-properties.tsv](vba-editor-properties.tsv) (120 object properties) and [vba-editor-enums.tsv](vba-editor-enums.tsv) (119 enum values). Configuration time, outside Graphics Designer. Not run on a live WinCC. Query: `read_manual.py --hmigo <name>` searches all three tables at once (function name, property or enum name, enum value).

```powershell
$reader = '.\wincc-script-reference\scripts\read_manual.py'
uv run --script $reader --hmigo CreateTag            # function: syntax, parameters, page, example ID
uv run --script $reader --hmigo TagType              # property and the enum it takes
uv run --script $reader --hmigo HMIGO_TAG_TYPE       # enum values with numbers
uv run --script $reader --hmigo TlgArchive           # all archive properties
```

This is the answer to "create the tag a dynamic or script uses" in [grafexe-bridge.md](grafexe-bridge.md): tag work is done through the `HMIGO` class, not through Graphics Designer's object model.

## The HMIGO class (pp. 3213-3215)

- One class, `HMIGO`, gives access to Tag Management, Tag Logging, Text Library and Alarm Logging. It lives in `HMIGenObjects.dll`, referenced automatically by the WinCC installation. In the VBA editor reference "HMI GeneralObjects 1.0 Type Library" (Tools > References).
- Create an instance with `Dim obj As New HMIGO` (or `Set obj = New HMIGO`). Use one instance per object you hold open at the same time; Tag Logging needs two, one for archive tags and one for the process value archive.
- The editor needs an open WinCC project. Do not have the editor open (Tag Management, Tag Logging, Text Library, Alarm Logging) while editing with VBA; the tag must not be open in Tag Management either (pp. 3216, 3231, 3274, 3291).
- Release the connection with `Set obj = Nothing` (p. 3214).
- Put `On Error GoTo` before the first HMIGO call and read `Err.Number`, `Err.Description`, `Err.Source` (HMIGO_000, p. 3215).

### Object state

The `ObjectState<...>` properties return `HMIGO_OBJECT_STATE` (p. 3214): `WINCC_CONNECTED` (1) connected to the project, established at the first call; `OBJECT_EMPTY` (2) no connection to the object; `OBJECT_OPENED` (3) the object is open and its parameters can be read and changed; `OBJECT_MODIFIED` (4) parameters changed, and unless the matching `Commit...` function is called the changes are not saved.

Typical flow from the manual's examples: `Get...` opens an existing object (state OPENED), assigning an object property makes it MODIFIED (HMIGO_002), `Commit...` writes the changes (calling it again writes later changes), `Close...` ends without saving modified parameters (p. 3220), `Create...` makes a new object and leaves it OPENED (HMIGO_003, p. 3226), `Delete...` removes it (HMIGO_004).

## Functions

| Editor | Functions (page) |
|---|---|
| Tag Management (3215-3230) | `CloseTag` 3220, `CommitTag` 3222, `CreateTag` 3224, `DeleteTag` 3226, `GetTag` 3228, `ListTag` 3229 |
| Tag Logging (3231-3273) | `Create/Get/Delete/Commit/Close` for `TlgArchive`, `TlgTag`, `TlgTrigger` (pp. 3241-3269) and `ListTlgArchive` 3269, `ListTlgTag` 3271, `ListTlgTrigger` 3273 |
| Text Library (3274-3290) | `CreateTextLanguage` 3275, `CreateText` 3276, `DeleteText` 3279, `DeleteTextLanguage` 3281, `GetText` 3283, `GetTextID` 3284, `ListText` 3287, `ModifyText` 3289 |
| Alarm Logging (3291-3308) | `CloseSingleAlarm` 3295, `CommitSingleAlarm` 3297, `CreateSingleAlarm` 3299, `DeleteSingleAlarm` 3303, `GetSingleAlarm` 3304, `ListSingleAlarm` 3305 |

Syntax as printed:

- `Expression.CreateTag(TagName, TagType, [Connection], [S7S5Address], [GroupName])` (p. 3224). `Connection` must already exist, otherwise the tag cannot be created; omitted means an internal tag. `S7S5Address` takes the suffix `,QC` to configure the quality code, for example `"DB1,DD0,QC"`. A missing `GroupName` creates the tag outside all groups; a group that does not exist is created (p. 3225).
- `Expression.GetTag(TagName)`, `DeleteTag(TagName)`, `CommitTag()`, `CloseTag()` (pp. 3220-3228).
- `Expression.ListTag(ListType, pListArray, [Filter])` (p. 3229); `ListType` is `HMIGO_TAG_LIST_TYPE` (`TAG_CHANNEL_UNITS` 0, `TAG_CHANNELS` 2, `TAG_CONNECTIONS` 3, `TAG_GROUPS` 4, `TAG_NAMES` 5); `Filter` accepts `*` and `?`; the result arrives in a Variant array (HMIGO_027).
- Text Library: `CreateText(LanguageID, Text, CreateMode, TextID)`, `GetText(LanguageID, TextID, Text)`, `GetTextID(LanguageID, Text, TextID)`, `ModifyText(LanguageID, TextID, Text)`, `DeleteText(TextID)`, `CreateTextLanguage(LanguageID)`, `DeleteTextLanguage(LanguageID)` (pp. 3275-3289).
- Alarm Logging: `CreateSingleAlarm(MessageNumber, ClassID, MessageTypeID, Text1ID, MessageTagName, MessageBit)` (p. 3299); `MessageNumber` 0 lets the system assign one and return it; `ClassID` is `HMIGO_SINGLE_ALARM_CLASS_IDS`.
- Tag Logging: `CreateTlgArchive(ArchiveName, ArchiveType)`, `CreateTlgTag(ArchiveName, TagName, [TagType])`, `CreateTlgTrigger(TriggerName, TriggerBase, TriggerFactor)`, and the `ListTlg...` forms (pp. 3249-3273).

Parameters, enum names and example IDs for every function are in `vba-editor-functions.tsv`; 32 of the 38 have a manual example (`HMIGO_nnn`).

## Object properties

Instead of passing every parameter to `Create...`, set properties on the open object (for example `objHMIGO.TagStart = 10`). The access column is the manual's Read/Write column (`Yes/no` is read-only, `Yes/yes` read/write).

| Editor | Properties (examples) | Count |
|---|---|---|
| Tag Management | `ObjectStateTag`, `TagName`, `TagGroupName`, `TagConnection`, `TagType` (`HMIGO_TAG_TYPE`), `TagMaximum`, `TagMinimum`, `TagStart`, `TagS5S7Address`, `TagUpdate`, `LengthText`, `TagScaleValid`, `TagScaleParam1..4`, `TagSubst`, `UseSubstValueOn...` (pp. 3217-3219) | 22 |
| Tag Logging | `TlgArchive...` (archive), `TlgTag...` (archive tag) and `TlgTrigger...` (trigger, for example `TlgTriggerBase`, `TlgTriggerName`, `TlgTriggerScheduleType`, `TlgTriggerStart...`); the `used_in` column says whether a property applies to the process value archive (P), the compressed archive (V), or both. The trigger table prints no Read/Write value, so `access` is empty for those rows (pp. 3232-3240) | 72 |
| Alarm Logging | `SingleAlarmMessageNumber`, `SingleAlarmClassID`, `SingleAlarmMessageTypeID`, `SingleAlarmTextXXID`, `SingleAlarmTagName`, `SingleAlarmMessageBit`, `SingleAlarmQuitTag`, `SingleAlarmArchiving`, ... (pp. 3292-3294) | 26 |
| Text Library | none; use the functions | 0 |

## Rules and traps from the pages

- **Binary tag start values are `0` or `1`.** `False` and `True` are no longer valid in WinCC VBA and cause an error; replace them in existing code (p. 3216).
- **Changing a tag's data type means deleting and recreating it.** Save its parameters first so they can be applied again (p. 3216).
- "Tag synchronization" is not addressable with VBA and exists only for internal tags; for external tags "Type Conversion" is not addressable (p. 3219).
- A tag name given anywhere in VBA does not create the tag. Create it with `CreateTag` (see [code-recipes.md](code-recipes.md#configuration-time-vba)).
- Each `Create...` example in the manual is written for a tag that does not exist yet and each `Get...`/`Delete...` example for one that does; the examples say so in their comments.

## Enumerations

`vba-editor-enums.tsv` holds the enum values the pages print with numbers (`HMIGO_OBJECT_STATE`, `HMIGO_TAG_TYPE`, `HMIGO_TAG_LIST_TYPE`, the Tag Logging archive, tag and trigger enums, `HMIGO_SINGLE_ALARM_CLASS_IDS`, and others). Some numbers are hexadecimal as printed (`TLG_TRIGGER_BASE_DAY` is `&H5265C00`). The lists in some parameter tables are wrapped over several lines; the extraction drops values it cannot place with confidence, so a list can be shorter than the manual's. Before using a value, read the page given in the table. Enum names are used without a prefix in code (`TAG_SIGNED_32BIT_VALUE`, HMIGO_003).

Two manual slips to know about: the example ID of `CloseSingleAlarm` is printed as `HMIGO_22` (p. 3295), and the section title for Tag Logging reads "VBA im Tag Logging" (p. 3231).
