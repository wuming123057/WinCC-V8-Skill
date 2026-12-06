# Changelog — wincc-script-reference

## Release 1.3.0 (2026-12-06)

- **WinCC V8.2 JavaScript (Global Script only)**: Added [references/js-v82-global-script.md](references/js-v82-global-script.md) documenting V8.2 JavaScript scope (picture-independent Global Script only), typical Runtime/Windows automation use cases, and the official online-only Siemens V8.2 documentation portal (`docs.wincc.siemens.cloud`).
- **Reader updates**: Added `--js-guide` / `--js-ref` selectors and graceful `PdfReadError` handling (exit code 2) in `read_manual.py`; documented `--ops` in the Lookup Commands table; removed the corrupted/truncated local 6 MiB V8.2 PDF export.

## Release 1.2.0 (2026-10-15)

- **Sources travel with the skill**: both manuals now live in [manuals/](manuals/): the scripting manual (the default for `read_manual.py` and the table builders, which previously expected it in the skill's parent folder) and the Chinese `CCStartStop` project-management excerpt (physical pages 1-7 = printed pages 35-41), which can be read with `--ops` (or `--pdf`). A missing PDF now reports the expected location and `--pdf`. See [Source identity](references/source-manual.md#source-identity). If you keep the PDF elsewhere, pass `--pdf`.
- **Environment**: only [uv](https://docs.astral.sh/uv/getting-started/installation/) is required; uv supplies Python and `pypdf` itself. New [prerequisite section and troubleshooting table](references/source-manual.md#prerequisite-uv-no-python-install-needed): how to check and install uv (WinGet or the standalone installer), the first-run download, and the rule to always call the reader as `uv run --script <read_manual.py> ...` (never bare `python`, `pip` or `uv run --with ...`).
- **Look up before acting**: any API fact needed by `wincc-engineering` or `wincc-operations`, and any new Graphics Designer member, is looked up here first (`--vba`, `--vba-object`, `--example`, then `--page N` and the next page), not probed on a live editor or searched in the TSV files by hand.
- New [Documents, the active picture and opening files](references/vba-object-model.md#documents-the-active-picture-and-opening-files-pp-2263-2270-2371-2372-2481-2668-2915-2916): `Documents.Open`, `ActiveDocument` following the input focus (p. 2668), no `Activate` method on a picture, the `LockedByCreatorID` overwrite check (VBA810/VBA811), and what was observed live. Added to the [manual inconsistencies](references/code-recipes.md#configuration-time-vba): the `HMIDocumentType…` vs `hmiOpenDocumentType…` enum names. Known gaps of the tables gained two entries (enum constants are not indexed; example titles name the last heading on a page).

## Release 1.1.0 (2026-10-14)

- Bundled lookup tables built from the PDF: printed index (3.8k entries), bookmark tree (354 sections), example catalog (about 1.2k code pages with the manual's example IDs). New `read_manual.py` modes `--api`, `--toc`, `--example`; none scans the PDF.
- New [code recipes](references/code-recipes.md) for Runtime VBS, ANSI-C and configuration-time VBA, including manual inconsistencies found while verifying the examples.
- Exact-contract references: [Runtime VBS objects](references/vbs-runtime-objects.md), [common VBS members](references/vbs-common-members.md), [ANSI-C picture functions](references/c-graphics-objects.md), [Graphics Designer VBA objects](references/vba-object-model.md), [VBA members, events and object names](references/vba-members-guide.md) and [VBA in other editors (HMIGO)](references/vba-other-editors.md).
- Extracted tables, all queried without scanning the PDF: ScreenItem type identifiers (`--type`), VBS members (`--member`), ANSI-C functions (`--cfunc`), the Graphics Designer VBA reference (`--vba`, `--vba-object`) and the HMIGO editors (`--hmigo`).
- Consistency pass: chapter page ranges checked against the PDF bookmarks, routing tables regrouped into lookup commands and contracts, known gaps of the generated tables documented in [source-manual.md](references/source-manual.md#known-gaps-in-the-generated-tables).
- New [grafexe bridge](references/grafexe-bridge.md): maps what `wincc-engineering` cannot do (property dynamics, triggers, direct connections, tags) to manual examples.
