# Source Manual and Bounded Lookup

## Source identity

Both source PDFs live in this skill's [manuals/](../manuals/) folder, so the skill carries its sources with it.

**Scripting manual** (the one all lookup tables are built from):

- Title: *WinCC V8.1: Scripting (VBS, ANSI-C, VBA)* / WinCC V8.1 system manual.
- Publisher: Siemens AG; online-help print, September 2024.
- Document ID: `A5E54073212-AA`.
- Local source: [WinCC V8.1 manual](../manuals/WinCC%20V8.1系统手册-脚本（VBS、ANSI-C、VBA）.pdf). This is the default for `read_manual.py` and for the table builders.
- Physical PDF pages: 3,362.
- Enrichment checked: 2026-10-10 (verified locators below); lookup tables built and guides written 2026-10-14.

**Project-management manual** (the `CCStartStop.exe` command line; the source of [wincc-operations](../../wincc-operations/references/ccstartstop-reference.md)):

- Title: *WinCC: Using WinCC (Part 1)*, section 1.5 "通过 Windows 提示符管理 WinCC 项目" (Managing WinCC projects via the Windows prompt), Chinese, Siemens system manual A5E54073212-AB, 02/2025.
- Local source: [通过 Windows 提示符管理 WinCC 项目](../manuals/通过%20Windows%20提示符管理%20WinCC%20项目.pdf), an excerpt of 7 physical pages. **Physical page 1 is printed page 35**, so printed page = physical page + 34 (pages 35-41).
- It has no lookup tables. Read it with the page and search modes by passing `--ops` (or `--operations`), or pass `--pdf` explicitly; the table modes (`--api`, `--vba`, ...) always describe the scripting manual:

  ```powershell
  $reader = '.\wincc-script-reference\scripts\read_manual.py'
  uv run --script $reader --ops --info
  uv run --script $reader --ops --page 1 --through 3
  uv run --script $reader --ops --find '/o' --start 1 --end 7
  ```

**WinCC V8.2 documentation (online-only)** — Siemens publishes WinCC V8.2 documentation **online only** at [WinCC V8 • WinCC V8](https://docs.wincc.siemens.cloud/) (no standalone offline V8.2 PDF manual). For WinCC V8.2 features—especially the new **JavaScript (Global Script only, picture-independent)**—treat the online portal as the primary source (see [js-v82-global-script.md](./js-v82-global-script.md)):

- *JavaScript for Creating Procedures and Actions V8.2*: [Siemens online docs](https://docs.wincc.siemens.cloud/r/Hw4ctqXr_ASHEztscEZYdg/fAqPigOueDmmC72xifHP0w) (`--js-guide` if a complete local PDF is placed in `manuals/`). Note (checked 2026-12-06): the earlier truncated 6 MiB export was removed; use the online docs as primary source.
- *JavaScript Reference V8.2*: [Siemens online docs (HMIRuntime JavaScript)](https://docs.wincc.siemens.cloud/r/IeSoBPE~hCmP0FC0aLEzGQ/Tudw8rBVuP6jO83Pskp95g) | [local PDF export](../manuals/JavaScript%20Reference%20V8.2.pdf) (`--js-ref`, 22 physical pages, image-only: `--info` succeeds while `--page` / `--find` require a text-layer/OCR PDF or consulting the online docs directly).
- Neither manual has generated `.tsv` tables; `--js-guide` and `--js-ref` apply only to `--info`, `--page`, and `--find`.

In the scripting manual, the checked API pages (165, 1010-1014, 1880, 1928, 2278, 2497-2498, 2810, 3043-3044) have matching printed and one-based physical page numbers. There is no offset for these locators. The helper always uses physical PDF pages; inspect the printed footer if using a different edition or PDF export, as the project-management excerpt shows (its offset is 34). Do not apply a mapping blindly to another file.

Native extraction preserves the readable signatures and nearby prose on these pages, but diagrams contain garbled glyphs and some words or code lines wrap. This is not complete layout/OCR validation. If a table, code line, enum value, or illustration is ambiguous, inspect the PDF visually or the installed WinCC help. Never repair ambiguous source syntax by guessing.

## Local read-only helper

[read_manual.py](../scripts/read_manual.py) uses uv's inline dependency support (`pypdf>=5,<8`, Python >=3.11). It reads the PDF locally, emits JSON, does not connect to WinCC, and does not write or upload the source. uv may restore the declared package into its managed cache; there is no pip or global Python installation step.

### Prerequisite: uv (no Python install needed)

The only tool a user must have is **uv**. uv finds a suitable Python itself, or downloads and manages one (a "managed" Python) when none is installed, then restores `pypdf` into its cache, all on the first `uv run --script`. Verified on the author's machine: no `python` on `PATH` at all, and `uv run --script read_manual.py` works with a uv-managed CPython.

1. Check: `uv --version`.
2. If it is not found, install uv (commands from the [uv installation guide](https://docs.astral.sh/uv/getting-started/installation/)):
   - WinGet: `winget install --id=astral-sh.uv -e`
   - or the standalone installer: `powershell -ExecutionPolicy ByPass -c "irm https://astral.sh/uv/install.ps1 | iex"` (it downloads and runs a script from the internet; the guide lists other methods, including release binaries on GitHub).
   - Open a **new** PowerShell afterwards so `PATH` is refreshed. The standalone installer puts `uv.exe` in `%USERPROFILE%\.local\bin`.
3. Optional: fetch Python ahead of time with `uv python install 3.12` (any version >=3.11). uv does this automatically when it is needed, so this only matters before going offline. `uv python list --only-installed` shows what uv manages.
4. Check the reader: `uv run --script .\wincc-script-reference\scripts\read_manual.py --info` should print `"status": "Info"` and `"page_count": 3362`. The first run needs internet access (Python and `pypdf` are downloaded once); later runs use uv's cache.

Always call the reader through `uv run --script <path to read_manual.py> ...`. Do not call `python` directly, run `pip install`, or `uv run --with pypdf python ...`: the script declares its own dependencies, and a bare `python` may not exist on the machine. If the table builders or tests are needed, they follow the same rule.

| Symptom | Cause and action |
|---|---|
| `uv` is not recognized | uv is not installed, or `PATH` was not refreshed: install it (above) or open a new PowerShell |
| First run stalls or fails while downloading | No internet, proxy or firewall for the Python or `pypdf` download. Use a network that can reach them once, or follow the uv documentation for proxies, mirrors and offline use; do not install Python by hand to work around it |
| `Manual lookup failed: The PDF was not found` | The PDF is not at the default location, `manuals\` inside the skill folder (the message prints the expected path). Put the manual there or pass `--pdf '<full path>'` |
| `Search a valid range of at most 300 pages` | `--find` takes at most 300 pages; split the range |
| Exit code 1 with `NotFound` | Not an error in the tool: nothing matched in that table or range. Broaden the term or use another mode |
| Pylance reports `reportMissingImports` for `pypdf` | Harmless; see [Tool validation and IDE environment](#tool-validation-and-ide-environment) |

Use the reader's modes before touching the TSV files directly: they rank matches, cap the output and print the page; a raw `grep` over a table finds the same row but without ranking or the related example IDs.

Recommended order for an unknown member: for Graphics Designer VBA `--vba <name>` (syntax, page, example IDs) and `--vba-object <object>` (what an object offers), otherwise `--api` to find the page; then `--example` for example pages, `--page` to read the page **and the next one** (a method's example often starts there: the `Open` method is on p. 2371 and its example on p. 2372), then answer. Use `--find` only for text that is not an index term, such as an enum constant, and keep to 300 pages per call.

Run in Windows PowerShell from the project root:

```powershell
$reader = '.\wincc-script-reference\scripts\read_manual.py'
uv run --script $reader --info
uv run --script $reader --api AddAction
uv run --script $reader --api Left --area vbs-reference
uv run --script $reader --toc 'Triggers'
uv run --script $reader --example CreateDynamic --lang vba
uv run --script $reader --example VBS104
uv run --script $reader --type HMIRectangle
uv run --script $reader --member Visible
uv run --script $reader --member Circle --kind property
uv run --script $reader --cfunc SetLeft
uv run --script $reader --cfunc framing --section Geometry
uv run --script $reader --vba CreateDynamic
uv run --script $reader --vba-object Circle --kind method
uv run --script $reader --hmigo CreateTag
uv run --script $reader --hmigo HMIGO_TAG_TYPE
uv run --script $reader --page 2278
uv run --script $reader --page 3043 --through 3044
uv run --script $reader --find 'AddAction' --start 2263 --end 2290 --limit 5
```

If installed elsewhere, resolve the script relative to the loaded skill directory, not the shell's current directory. By default the PDF is `manuals\WinCC V8.1系统手册-脚本（VBS、ANSI-C、VBA）.pdf` inside the skill folder; supply `--pdf 'D:\Manuals\WinCC.pdf'` when it is elsewhere, or to read the project-management excerpt (see [Source identity](#source-identity)).

- Read at most three consecutive pages per call.
- Search is case-insensitive literal text, not regex. Specify both `--start` and `--end`; at most 300 pages per call.
- Search returns at most ten matching pages by default (maximum 20), with short excerpts. Read the matched page and adjacent continuation page before asserting a contract.
- `complete_range_scanned=false` means the hit limit stopped the search. It is not an exhaustive result.
- `--api`, `--toc`, `--example`, `--type`, `--member`, `--cfunc`, `--vba`, `--vba-object` and `--hmigo` read only the bundled TSV files, never the PDF. Default 10 hits, at most 100; `truncated=true` means more matches exist, so narrow with `--area`, `--lang`, `--kind`, `--section` or a longer term.
- Exit 0: information, page read, or hits; exit 1: `NotFound` within the scanned range or index; exit 2: invalid input, missing source, or textless page. Other PDF/parser failures surface as errors, not empty success.
- A failed search does not prove a member is absent from WinCC. Broaden to the relevant next range or inspect help; extraction may split words.
- Do not dump the whole PDF or combine all chapters into the skill.

### Printed index and bookmark tables

`api-index.tsv` (columns `term`, `context`, `area`, `pages`) is parsed from the manual's own index (PDF pages 3309-3362); `manual-toc.tsv` (`level`, `start`, `end`, `title`) from the PDF bookmarks. Both use physical PDF pages, which equal printed pages in this file.

- `--api` ranks exact matches (including the last segment of a qualified name such as `Methods:Write`) first, then prefix, substring, and finally matches in the parent context.
- Naming follows the manual: VBS members are qualified, for example `Methods:Write`, `Properties in VBS:Top`, `ScreenItem:Rectangle`; VBA members have the group in `context`, for example `Compiled` under `Properties`. The same word may therefore appear in several areas; filter with `--area`.
- `context` is rebuilt from the index indentation. A child entry at the top of a column or page continuation may have an empty context.
- A page value like `1359-1449` is a range the manual lists for a whole function group (for example the C runtime-library functions such as `abs`, `memchr`, `abort`), not a single signature page. Search that range with `--find`.
- The index lists where a topic is documented. It is not evidence of a signature; read the cited page first.
- Areas: `vbs-guide`, `vbs-reference`, `vbs-examples`, `vbs-basics`, `c-guide`, `c-standard-functions`, `c-internal-functions`, `c-examples`, `c-lists`, `c-structures`, `vba-guide`, `vba-reference`, `vba-other-editors`.
- Regenerate after replacing the PDF with another edition: `uv run --script .\wincc-script-reference\scripts\build_api_index.py`. It fails when the index layout differs from the checked constants; review them rather than forcing output.

### Example catalog

`examples-catalog.tsv` (columns `page`, `language`, `section`, `titles`, `apis`, `ids`, `code_lines`) lists the pages of the VBS, C and VBA ranges that contain example code. It stores pointers only, no code. `--example` matches, in order: the manual's example ID (for example `VBS104`, `VBA62`), an API name in `apis`, a word in `titles`, a word in `section`, then a partial API name. Among equal ranks, pages that use fewer APIs come first because they are usually the focused example. Add `--lang vbs|c|vba` to narrow.

- `apis` lists the documented members that appear in the page's code lines, rarest first; boilerplate such as `ActiveDocument` sorts last and is cut off on long pages.
- The catalog is built from text heuristics: code-like lines (at least four) or a manual example marker such as `'VBS104`. A short example without a marker can be missed, and a prose-heavy page can occasionally be included. Use it to find candidates, then read the page.
- A description page often does not contain the example. Its "See also" list names the example page, for example `GetTagBit example (page 1978)`; the C examples sit in pp. 1951-2036.
- Regenerate after the index tables exist: `uv run --script .\wincc-script-reference\scripts\build_example_catalog.py` (about 20 seconds).

### Object type identifiers

`vbs-object-types.tsv` (columns `type_id`, `object_type`, `group`, `page`) lists the 53 "Type Identifier in VBS" values from the ScreenItem object-type pages (pp. 173-362). `--type <identifier or name>` ranks an exact match first, then a prefix, then a substring.

- The identifier is what `ScreenItem.Type` returns at Runtime. It is not unique per object type: `HMIBar`, `HMISlider` and `HMIButton` each appear for two object types.
- Names come from the page's own description and are matched to the index spelling; a few controls keep the manual's spelling. Rows are skipped where the page prints no `HMI...` identifier (the generic `Control` page, p. 217, and the OLE element page, p. 229, which return a ProgID instead).
- Regenerate with `uv run --script .\wincc-script-reference\scripts\build_object_types.py` after the index tables exist.

### VBS member and ANSI-C function tables

`vbs-members.tsv` (`name`, `kind`, `type`, `access`, `page`, `applies_to`, `summary`; 1,433 rows) is extracted from the VBS reference pages (pp. 364-1017). `kind` is `property` or `method` for object-model members and `attribute` for the separate per-control attribute pages. `--member <name>` ranks an exact name, then prefix, then substring, then object types in `applies_to` (`--member Circle`); `--kind` narrows.

- `type` and `access` are filled only when the page prints them. Most pages do not, so an empty cell means "not stated".
- `summary` is the first sentence, cut at 110 characters; on some pages the PDF text layer loses the first letter.
- Regenerate with `uv run --script .\wincc-script-reference\scripts\build_vbs_members.py`.

`c-functions.tsv` (`name`, `return_type`, `parameters`, `page`, `section`, `example_page`, `summary`; 773 rows) is extracted from pp. 1150-1950. `--cfunc <name>` ranks name, prefix, substring, then description words (`--cfunc framing`); `--section Geometry|Color|Font|tag|Alarm|...` narrows.

- Both layouts of the manual are parsed: functions with a "Function" description and a Syntax block, and standard functions whose heading is the signature line.
- Where the heading and the syntax line name differ (the manual has such cases, for example `GetTextListSort` over `GetTextListSortType(...)`), the row keeps the heading name and the summary says what the syntax line prints.
- Not every index entry is a function page: patterns such as `GetTagXXXStateWait` and some obsolete or SplitScreenManager entries are not in the table, and a few functions whose syntax line is missing from the PDF text layer (for example `SetTagChar`) are absent. Fall back to `--api` and read the page.
- Return types are normalised only for common C types; parameter lists are as printed.
- Regenerate with `uv run --script .\wincc-script-reference\scripts\build_c_functions.py`.

### VBA reference tables

`vba-members.tsv` (`name`, `kind`, `qualifier`, `page`, `section`, `syntax`, `type`, `access`, `vba_name`, `objects`, `examples`, `summary`; 792 rows) is extracted from pp. 2225-3212. `kind` is property, method, event, object or listing. `--vba <name>` ranks an exact name or VBA object name (`HMICircle`) first, then prefix, substring, then owners in `objects`; object pages sort before a property of the same name. `--kind` narrows.

`vba-object-members.tsv` (`object`, `member`, `kind`, `page`; 2,338 rows) holds the properties, methods and events each object page links to under "See also"; `--vba-object <object or VBA name>` lists them.

- Headings are parsed across pages (a "See also" list can run onto the next page) and need a following `Description` label, so prose and sub-headings are not taken as members. Coverage against the printed index of properties, methods and events is about 97%; a few headings cut by line breaks are missing (for example `FontColor`, `Hotkeys`, `Layer00Color`).
- A page may describe one property for several objects; `objects` shows only the owners it links to.
- Event syntax is the handler signature; a leading note about registering the application object is skipped.
- Names, `vba_name` values and syntax are as printed, including the manual's mistakes (see [vba-members-guide.md](vba-members-guide.md)).
- Regenerate with `uv run --script .\wincc-script-reference\scripts\build_vba_members.py`.

### VBA in other editors (HMIGO)

`vba-editor-functions.tsv` (38 rows: `name`, `editor`, `page`, `syntax`, `parameters`, `enums`, `examples`, `summary`), `vba-editor-properties.tsv` (120 rows: `editor`, `property`, `enum`, `access`, `used_in`, `page`, `description`) and `vba-editor-enums.tsv` (119 rows: `enum`, `value`, `number`, `page`) come from pp. 3213-3308. `--hmigo <term>` searches all three: function name, property name or enum type, enum value, ranked exact, prefix, substring; the limit applies to each table.

- Property rows come from the "Object property / Description / Read/Write" tables. `access` is empty for the Tag Logging trigger table, which prints no Read/Write value; `used_in` is P (process value archive), V (compressed archive) or both.
- Enum values are kept only when they can be placed reliably: values are dropped when the enumeration name is cut by a line break and cannot be completed, when the value also fits another enumeration better, or when it is an un-numbered repeat. A list can therefore be shorter than the manual's. Numbers may be hexadecimal as printed (`&H3E8`).
- Regenerate with `uv run --script .\wincc-script-reference\scripts\build_vba_editors.py` (needs `build_vba_members.py` next to it).

### Rebuilding the tables

Only needed after replacing the PDF with another edition. Run from the project root; the order matters because later builders read earlier tables. Review the builders' layout constants and the tests' expectations instead of forcing output when a builder fails.

```powershell
$s = '.\wincc-script-reference\scripts'
uv run --script "$s\build_api_index.py"          # api-index.tsv, manual-toc.tsv
uv run --script "$s\build_example_catalog.py"    # needs the two tables above
uv run --script "$s\build_object_types.py"       # needs api-index.tsv
uv run --script "$s\build_vbs_members.py"
uv run --script "$s\build_c_functions.py"
uv run --script "$s\build_vba_members.py"
uv run --script "$s\build_vba_editors.py"        # imports build_vba_members.py
```

### Known gaps in the generated tables

The tables come from the PDF text layer, which wraps and splits words. They are reliable for locating a page and usually for the signature, and unreliable in these ways:

- **Index** (`api-index.tsv`): sub-entries that start a column or page can lack their parent context; grouped C library functions share one range.
- **Examples** (`examples-catalog.tsv`): short examples without an example ID can be missed.
- **VBS members** (`vbs-members.tsv`): type and access are given only where the page prints them (a minority); the first letter of a summary can be lost.
- **C functions** (`c-functions.tsv`): about 150 index entries are not in the table (parts of SplitScreenManager, obsolete functions, `GetTagXXX...` pattern pages, and a few functions whose syntax line is missing from the text layer, for example `SetTagChar`).
- **VBA members** (`vba-members.tsv`): about 3% of the printed index's properties, methods and events are missing because their headings are cut by line breaks; `objects` lists the owners a page links to, not necessarily every owner.
- **HMIGO tables**: enum value lists can be shorter than the manual's; trigger-table rows have no `access` value because the manual prints none.
- **Manual mistakes are kept as printed** (placeholder syntax, copied signatures, differing names); the guides name the ones found.
- **Enum constants are not indexed.** Names such as `hmiOpenDocumentTypeVisible` are not in `api-index.tsv` or the VBA tables (`--vba` and `--api` return `NotFound`), and the manual does not print the numeric values of the Graphics Designer enums. Locate them with `--find <part of the name> --start A --end B` (300 pages per call; for example `OpenDocumentType` appears on pp. 2270, 2312, 2372 and 2915-2916) and take the value from the installed type library on the target. The HMIGO enums are the exception (`--hmigo`, with numbers).
- **Example titles** (`examples-catalog.tsv`) name the last heading on the page: `--example VBA175` reports the page of the `PasteClipboard Method` title, but the code on it (p. 2372) is the example of the `Open` method that ends there. Read the page, and the previous one, before trusting the title.

### Tool validation and IDE environment

The lookup helper and the table builders have offline unittest suites:

```powershell
uv run --script '.\wincc-script-reference\tests\test_read_manual.py' -v
uv run --script '.\wincc-script-reference\tests\test_build_api_index.py' -v
uv run --script '.\wincc-script-reference\tests\test_build_example_catalog.py' -v
uv run --script '.\wincc-script-reference\tests\test_build_object_types.py' -v
uv run --script '.\wincc-script-reference\tests\test_build_vbs_members.py' -v
uv run --script '.\wincc-script-reference\tests\test_build_c_functions.py' -v
uv run --script '.\wincc-script-reference\tests\test_build_vba_members.py' -v
uv run --script '.\wincc-script-reference\tests\test_build_vba_editors.py' -v
```

The tests use temporary files, a mocked PDF reader, and synthetic index and code fragments; actual cited PDF pages were also read with the helper. Neither validation connects to WinCC. VS2026 and Node.js/nvm are not required.

Inline dependencies are restored by uv for script execution, not installed into an unrelated editor interpreter. Pylance may therefore show `reportMissingImports` for `pypdf` when the selected interpreter does not contain it, even though `uv run --script` works. Do not install it globally or change the user's editor interpreter silently to remove that warning.

## Exact locators

| Area | Member / topic | Printed and checked PDF page(s) |
|---|---|---|
| VBS | Tag object and initial state | 165 |
| VBS | Tag `Write`, modes, error semantics and examples | 1010-1013 |
| VBS | TagSet `Write` differences | 1013-1014 |
| C | GetTag family, image versus direct AS read | 1820-1823 |
| C | `GetTagBit` | 1880 |
| C | SetTag family, State/Wait distinctions | 1890-1891 |
| C | `SetTagBitState` and return semantics | 1904-1905 |
| C | `SetTagBit` | 1928 |
| C | `SetTagByte` / `SetTagDouble` / `SetTagDWord` / `SetTagFloat` | 1929 / 1931 / 1932 / 1933 |
| C | Tag status codes | 2048 |
| VBA | Configuration of Runtime event-driven actions | 2167-2168 |
| VBA | `Actions.AddAction` | 2278 |
| VBA | `HMIActions` collection | 2415-2416 |
| VBA | `HMIEvents` and event index mapping | 2497-2499 |
| VBA | `HMIScriptInfo` | 2604-2606 |
| VBA | `Actions`; internal-only `ActionType` | 2666-2667 |
| VBA | `Compiled` | 2773-2774 |
| VBA | `EventName` / `EventType` | 2809 / 2810-2811 |
| VBA | `Prototype` / `ScriptType` | 3001 / 3023 |
| VBA | `SourceCode` body boundary and VBS example | 3043-3044 |

For anything outside this list, find the page with the lookups above (`--api`, `--member`, `--cfunc`, `--vba`, `--hmigo`) and read it; the chapter ranges in [ch15](../chapters/ch15-vbs-reference.md), [ch31](../chapters/ch31-c-api-reference.md) and [ch37](../chapters/ch37-vba-api-reference.md) are only navigation.

## Evidence labels

1. **Manual-confirmed**: a contract explicitly supported by the identified edition and cited pages.
2. **Target-tested**: record installed WinCC version, object/context, exact operation and observed result. Distinguish in-memory readback, compilation, persistence and Runtime behavior.
3. **Unconfirmed**: missing or ambiguous source, numeric enum mapping, or target behavior not yet checked. Stop short of claiming compatibility.

Keep field observations distinct from the book-derived reference. None of the enrichment implies a live WinCC test or permission to change a picture.
