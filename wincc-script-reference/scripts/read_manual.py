# /// script
# requires-python = ">=3.11"
# dependencies = ["pypdf>=5,<8"]
# ///
"""Read bounded pages, look up members in the printed index, or locate literal text in a local WinCC PDF."""

import argparse
import json
import sys
from pathlib import Path

from pypdf import PdfReader
from pypdf.errors import PdfReadError

MANUAL_NAME = "WinCC V8.1系统手册-脚本（VBS、ANSI-C、VBA）.pdf"
OPERATIONS_MANUAL_NAME = "通过 Windows 提示符管理 WinCC 项目.pdf"
JS_GUIDE_MANUAL_NAME = "JavaScript for Creating Procedures and Actions V8.2.pdf"
JS_REF_MANUAL_NAME = "JavaScript Reference V8.2.pdf"
MANUALS_DIR = Path(__file__).resolve().parents[1] / "manuals"
MAX_READ_PAGES = 3
MAX_SEARCH_PAGES = 300
MAX_TEXT_HITS = 20
MAX_INDEX_HITS = 100
DEFAULT_INDEX_DIR = Path(__file__).resolve().parents[1] / "references"


def positive_int(value: str) -> int:
    number = int(value)
    if number < 1:
        raise argparse.ArgumentTypeError("Expected a positive integer.")
    return number


def build_parser() -> argparse.ArgumentParser:
    parser = argparse.ArgumentParser(description=__doc__)
    parser.add_argument("--pdf", type=Path, default=MANUALS_DIR / MANUAL_NAME)
    manual_select = parser.add_mutually_exclusive_group()
    manual_select.add_argument(
        "--ops",
        "--operations",
        action="store_true",
        help="Target the project-management manual (CCStartStop, physical pages 1-7 = printed 35-41) instead of the scripting manual.",
    )
    manual_select.add_argument(
        "--js-guide",
        action="store_true",
        help="Target the WinCC V8.2 'JavaScript for Creating Procedures and Actions' manual (Global Script only).",
    )
    manual_select.add_argument(
        "--js-ref",
        action="store_true",
        help="Target the WinCC V8.2 'JavaScript Reference' manual (Global Script only).",
    )
    mode = parser.add_mutually_exclusive_group(required=True)
    mode.add_argument("--info", action="store_true")
    mode.add_argument("--page", type=positive_int, help="One-based physical PDF page.")
    mode.add_argument("--find", help="Case-insensitive literal text, not a regular expression.")
    mode.add_argument("--api", help="Look up a member or topic in the manual's printed index (no PDF scan).")
    mode.add_argument("--toc", help="Look up a section title in the PDF bookmarks (no PDF scan).")
    mode.add_argument("--example", help="Find pages with example code by API name, title word, or example ID such as VBS104.")
    mode.add_argument("--type", help="Look up a ScreenItem VBS type identifier or object name, such as HMIRectangle or Rounded.")
    mode.add_argument("--member", help="Look up a VBS property, method or control attribute by name or by the object type it applies to.")
    mode.add_argument("--cfunc", help="Look up an ANSI-C function signature by name or description word, such as SetLeft or framing.")
    mode.add_argument("--vba", help="Look up a VBA event, method, property, object or listing by name.")
    mode.add_argument("--vba-object", help="List the properties, methods and events that a VBA object page lists, such as Circle.")
    mode.add_argument("--hmigo", help="Look up the HMIGO functions, properties and enum values of the Tag Management, Tag Logging, Text Library and Alarm Logging editors.")
    parser.add_argument("--through", type=positive_int, help="Last page to read (maximum three pages).")
    parser.add_argument("--start", type=positive_int, help="First search page; required with --find.")
    parser.add_argument("--end", type=positive_int, help="Last search page; required with --find.")
    parser.add_argument("--area", help="Restrict --api to one area, such as vba-reference or c-internal-functions.")
    parser.add_argument("--lang", choices=("vbs", "c", "vba"), help="Restrict --example to one language.")
    parser.add_argument(
        "--kind",
        choices=("property", "method", "attribute", "event", "object", "listing"),
        help="Restrict --member (property, method, attribute), --vba (property, method, event, object, listing) or --vba-object (property, method, event).",
    )
    parser.add_argument("--section", help="Restrict --cfunc to a function group, such as Geometry, Color, tag or Alarm.")
    parser.add_argument("--index-dir", type=Path, default=DEFAULT_INDEX_DIR, help="Folder with the generated .tsv tables.")
    parser.add_argument(
        "--limit",
        type=positive_int,
        default=10,
        help=f"Maximum hits (at most {MAX_TEXT_HITS} for --find, {MAX_INDEX_HITS} for the table lookups).",
    )
    return parser


def read_table(path: Path) -> list[dict[str, str]]:
    with path.open(encoding="utf-8", newline="") as handle:
        header, *rows = handle.read().splitlines()
    names = header.split("\t")
    return [dict(zip(names, row.split("\t"))) for row in rows if row]


def rank_toc(rows: list[dict[str, str]], needle: str) -> list[tuple]:
    return [
        (0 if row["title"].casefold() == needle else 1, int(row["start"]), row)
        for row in rows
        if needle in row["title"].casefold()
    ]


def rank_api(rows: list[dict[str, str]], needle: str, area: str | None) -> list[tuple]:
    ranked = []
    for row in rows:
        if area is not None and row["area"] != area:
            continue
        term, context = row["term"].casefold(), row["context"].casefold()
        # Qualified names such as "Methods:Write" match on their last segment too.
        tail = term.rsplit(":", 1)[-1]
        if needle in (term, tail):
            rank = 0
        elif term.startswith(needle) or tail.startswith(needle):
            rank = 1
        elif needle in term:
            rank = 2
        elif needle in context:
            rank = 3
        else:
            continue
        ranked.append((rank, len(term), row))
    return ranked


def rank_example(rows: list[dict[str, str]], needle: str, language: str | None) -> list[tuple]:
    ranked = []
    for row in rows:
        if language is not None and row["language"] != language:
            continue
        ids = [value.casefold() for value in row["ids"].split(",") if value]
        apis = [value.casefold() for value in row["apis"].split(",") if value]
        if needle in ids:
            rank = 0
        elif needle in apis:
            rank = 1
        elif needle in row["titles"].casefold():
            rank = 2
        elif needle in row["section"].casefold():
            rank = 3
        elif any(needle in value for value in apis):
            rank = 4
        else:
            continue
        # Pages that exercise fewer APIs are usually the focused example for the term.
        ranked.append((rank, len(apis) * 10_000 + int(row["page"]), row))
    return ranked


def rank_type(rows: list[dict[str, str]], needle: str) -> list[tuple]:
    ranked = []
    for row in rows:
        identifier, name = row["type_id"].casefold(), row["object_type"].casefold()
        if needle in (identifier, name):
            rank = 0
        elif identifier.startswith(needle) or name.startswith(needle):
            rank = 1
        elif needle in identifier or needle in name:
            rank = 2
        else:
            continue
        ranked.append((rank, int(row["page"]), row))
    return ranked


def rank_member(rows: list[dict[str, str]], needle: str, kind: str | None) -> list[tuple]:
    ranked = []
    for row in rows:
        if kind is not None and row["kind"] != kind:
            continue
        name = row["name"].casefold()
        if name == needle:
            rank = 0
        elif name.startswith(needle):
            rank = 1
        elif needle in name:
            rank = 2
        elif needle in row["applies_to"].casefold():
            rank = 3
        else:
            continue
        # Object-model members come before control-attribute descriptions of the same name.
        ranked.append((rank * 10 + (1 if row["kind"] == "attribute" else 0), int(row["page"]), row))
    return ranked


def rank_cfunc(rows: list[dict[str, str]], needle: str, section: str | None) -> list[tuple]:
    ranked = []
    for row in rows:
        if section is not None and section.casefold() not in row["section"].casefold():
            continue
        name = row["name"].casefold()
        if name == needle:
            rank = 0
        elif name.startswith(needle):
            rank = 1
        elif needle in name:
            rank = 2
        elif needle in row["summary"].casefold():
            rank = 3
        else:
            continue
        ranked.append((rank, int(row["page"]), row))
    return ranked


KIND_WEIGHT = {"object": 0, "listing": 1, "method": 2, "event": 3, "property": 4}


def rank_vba(rows: list[dict[str, str]], needle: str, kind: str | None) -> list[tuple]:
    ranked = []
    for row in rows:
        if kind is not None and row["kind"] != kind:
            continue
        name = row["name"].casefold()
        if name == needle or row["vba_name"].casefold() == needle:
            rank = 0
        elif name.startswith(needle):
            rank = 1
        elif needle in name:
            rank = 2
        elif needle in row["objects"].casefold().split(";"):
            rank = 3
        else:
            continue
        ranked.append((rank * 10 + KIND_WEIGHT.get(row["kind"], 5), int(row["page"]), row))
    return ranked


def rank_vba_object(rows: list[dict[str, str]], needle: str, kind: str | None, aliases: dict[str, str]) -> list[tuple]:
    ranked = []
    for row in rows:
        if kind is not None and row["kind"] != kind:
            continue
        owner = row["object"].casefold()
        if owner == needle or (needle in aliases and owner == aliases[needle]):
            rank = 0
        elif owner.startswith(needle):
            rank = 1
        elif needle in owner:
            rank = 2
        else:
            continue
        ranked.append((rank, row["object"].casefold() + "|" + row["member"].casefold(), row))
    return ranked


def lookup_hmigo(args: argparse.Namespace, needle: str) -> dict:
    """Search the three HMIGO tables; the limit applies to each table separately."""
    def rank(rows: list[dict[str, str]], fields: tuple[str, ...]) -> list[dict[str, str]]:
        scored = []
        for row in rows:
            values = [row[field].casefold() for field in fields]
            if needle in values:
                score = 0
            elif any(value.startswith(needle) for value in values):
                score = 1
            elif any(needle in value for value in values):
                score = 2
            else:
                continue
            scored.append((score, int(row["page"]), row))
        scored.sort(key=lambda item: item[:2])
        return [row for _, _, row in scored]

    functions = rank(read_table(args.index_dir / "vba-editor-functions.tsv"), ("name",))
    properties = rank(read_table(args.index_dir / "vba-editor-properties.tsv"), ("property", "enum"))
    enums = rank(read_table(args.index_dir / "vba-editor-enums.tsv"), ("value", "enum"))
    total = len(functions) + len(properties) + len(enums)
    return {
        "source": str(args.index_dir),
        "page_numbering": "physical PDF, one-based",
        "status": "Found" if total else "NotFound",
        "search": args.hmigo,
        "total_matches": total,
        "truncated": any(len(rows) > args.limit for rows in (functions, properties, enums)),
        "functions": functions[: args.limit],
        "properties": properties[: args.limit],
        "enums": enums[: args.limit],
    }


def lookup_index(args: argparse.Namespace) -> dict:
    if args.limit > MAX_INDEX_HITS:
        raise ValueError(f"--limit must not exceed {MAX_INDEX_HITS} for the table lookups.")
    if args.through is not None or args.start is not None or args.end is not None:
        raise ValueError("--through, --start and --end do not apply to the table lookups.")
    if args.area is not None and args.api is None:
        raise ValueError("--area applies only to --api.")
    if args.lang is not None and args.example is None:
        raise ValueError("--lang applies only to --example.")
    if args.kind is not None and args.member is None and args.vba is None and args.vba_object is None:
        raise ValueError("--kind applies only to --member, --vba and --vba-object.")
    if args.section is not None and args.cfunc is None:
        raise ValueError("--section applies only to --cfunc.")
    search = next(
        value for value in (args.api, args.toc, args.example, args.type, args.member, args.cfunc, args.vba, args.vba_object, args.hmigo)
        if value is not None
    )
    needle = search.strip().casefold()
    if not needle:
        raise ValueError("The lookup term must contain non-whitespace text.")

    if args.hmigo is not None:
        return lookup_hmigo(args, needle)
    if args.toc is not None:
        path, key = args.index_dir / "manual-toc.tsv", "sections"
        ranked = rank_toc(read_table(path), needle)
    elif args.example is not None:
        path, key = args.index_dir / "examples-catalog.tsv", "pages"
        ranked = rank_example(read_table(path), needle, args.lang)
    elif args.type is not None:
        path, key = args.index_dir / "vbs-object-types.tsv", "types"
        ranked = rank_type(read_table(path), needle)
    elif args.member is not None:
        path, key = args.index_dir / "vbs-members.tsv", "members"
        ranked = rank_member(read_table(path), needle, args.kind)
    elif args.cfunc is not None:
        path, key = args.index_dir / "c-functions.tsv", "functions"
        ranked = rank_cfunc(read_table(path), needle, args.section)
    elif args.vba is not None:
        path, key = args.index_dir / "vba-members.tsv", "vba"
        ranked = rank_vba(read_table(path), needle, args.kind)
    elif args.vba_object is not None:
        path, key = args.index_dir / "vba-object-members.tsv", "object_members"
        # "HMICircle" (the VBA object name) maps to the object page named "Circle".
        aliases = {
            row["vba_name"].casefold(): row["name"].casefold()
            for row in read_table(args.index_dir / "vba-members.tsv")
            if row["kind"] in ("object", "listing") and row["vba_name"]
        }
        ranked = rank_vba_object(read_table(path), needle, args.kind, aliases)
    else:
        path, key = args.index_dir / "api-index.tsv", "entries"
        ranked = rank_api(read_table(path), needle, args.area)

    ranked.sort(key=lambda item: item[:2])
    total = len(ranked)
    return {
        "source": str(path),
        "page_numbering": "physical PDF, one-based",
        "status": "Found" if total else "NotFound",
        "search": search,
        "total_matches": total,
        "truncated": total > args.limit,
        key: [row for _, _, row in ranked[: args.limit]],
    }


def extract_page(reader: PdfReader, number: int) -> str:
    text = reader.pages[number - 1].extract_text()
    if not text or not text.strip():
        raise ValueError(f"PDF page {number} has no extractable text; inspect it visually or use OCR.")
    return text


TABLE_MODES = ("api", "toc", "example", "type", "member", "cfunc", "vba", "vba_object", "hmigo")


def query(args: argparse.Namespace) -> dict:
    is_ops = getattr(args, "ops", False)
    is_js_guide = getattr(args, "js_guide", False)
    is_js_ref = getattr(args, "js_ref", False)
    alt_flag = "--ops" if is_ops else ("--js-guide" if is_js_guide else ("--js-ref" if is_js_ref else None))
    if alt_flag and any(getattr(args, mode) is not None for mode in TABLE_MODES):
        raise ValueError(f"{alt_flag} applies only to page reading (--page, --find, --info); table modes index the V8.1 VBS/C/VBA scripting manual.")
    if any(getattr(args, mode) is not None for mode in TABLE_MODES):
        return lookup_index(args)
    if args.area is not None:
        raise ValueError("--area applies only to --api.")
    if args.lang is not None:
        raise ValueError("--lang applies only to --example.")
    if args.kind is not None:
        raise ValueError("--kind applies only to --member, --vba and --vba-object.")
    if args.section is not None:
        raise ValueError("--section applies only to --cfunc.")

    selected_name = MANUAL_NAME
    if is_ops:
        selected_name = OPERATIONS_MANUAL_NAME
    elif is_js_guide:
        selected_name = JS_GUIDE_MANUAL_NAME
    elif is_js_ref:
        selected_name = JS_REF_MANUAL_NAME

    target = args.pdf
    if alt_flag and args.pdf == MANUALS_DIR / MANUAL_NAME:
        target = MANUALS_DIR / selected_name

    try:
        source = target.resolve(strict=True)
    except FileNotFoundError:
        default_target = MANUALS_DIR / selected_name
        found = None
        if target == default_target and MANUALS_DIR.is_dir():
            if is_ops:
                pattern = "*提示符*"
            elif is_js_guide:
                pattern = "*JavaScript*Procedures*"
            elif is_js_ref:
                pattern = "*JavaScript*Reference*"
            else:
                pattern = "*脚本*"
            matches = list(MANUALS_DIR.glob(pattern + "*.pdf"))
            if matches:
                found = matches[0].resolve()
        if found is not None:
            source = found
        else:
            raise FileNotFoundError(
                f"The PDF was not found: {target}. The default is {default_target}; "
                "put the manual there or pass --pdf <path>."
            ) from None
    if not source.is_file() or source.suffix.lower() != ".pdf":
        raise ValueError("The source must be a local PDF file.")
    if args.limit > MAX_TEXT_HITS:
        raise ValueError(f"--limit must not exceed {MAX_TEXT_HITS}.")
    if args.page is None and args.through is not None:
        raise ValueError("--through requires --page.")
    if args.find is None and (args.start is not None or args.end is not None):
        raise ValueError("--start and --end require --find.")

    reader = PdfReader(source)
    total = len(reader.pages)
    result = {"source": str(source), "page_count": total, "page_numbering": "physical PDF, one-based"}
    if is_ops:
        result["printed_page_offset"] = 34
    if args.info:
        result["status"] = "Info"
        return result
    if args.page is not None:
        end = args.through if args.through is not None else args.page
        if not 1 <= args.page <= end <= total or end - args.page + 1 > MAX_READ_PAGES:
            raise ValueError(f"Read a valid range of at most {MAX_READ_PAGES} pages within 1..{total}.")
        result["status"] = "Read"
        result["pages"] = [
            {"pdf_page": number, "text": extract_page(reader, number)}
            for number in range(args.page, end + 1)
        ]
        return result

    if args.find is None or not args.find.strip():
        raise ValueError("--find must contain non-whitespace text.")
    if args.start is None or args.end is None:
        raise ValueError("--find requires both --start and --end.")
    if not 1 <= args.start <= args.end <= total or args.end - args.start + 1 > MAX_SEARCH_PAGES:
        raise ValueError(f"Search a valid range of at most {MAX_SEARCH_PAGES} pages within 1..{total}.")

    hits = []
    scanned_through = args.start - 1
    for number in range(args.start, args.end + 1):
        text = extract_page(reader, number)
        scanned_through = number
        position = text.casefold().find(args.find.casefold())
        if position >= 0:
            hits.append({"pdf_page": number, "excerpt": text[max(0, position - 160):position + 400]})
            if len(hits) == args.limit:
                break
    result.update(
        status="Found" if hits else "NotFound",
        search=args.find,
        requested_range=[args.start, args.end],
        scanned_through=scanned_through,
        complete_range_scanned=scanned_through == args.end,
        hits=hits,
    )
    return result


def main(argv: list[str] | None = None) -> int:
    args = build_parser().parse_args(argv)
    try:
        result = query(args)
    except (OSError, ValueError, PdfReadError) as error:
        print(f"Manual lookup failed: {error}", file=sys.stderr)
        return 2
    print(json.dumps(result, ensure_ascii=False, indent=2))
    return 1 if result["status"] == "NotFound" else 0


if __name__ == "__main__":
    sys.stdout.reconfigure(encoding="utf-8")
    sys.stderr.reconfigure(encoding="utf-8")
    raise SystemExit(main())
