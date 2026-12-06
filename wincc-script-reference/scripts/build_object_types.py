# /// script
# requires-python = ">=3.11"
# dependencies = ["pypdf>=5,<8"]
# ///
"""Extract the VBS type identifier of every ScreenItem object type (manual pp. 172-362).

Writes references/vbs-object-types.tsv. Read-only on the PDF. Needs references/api-index.tsv and manual-toc.tsv
from build_api_index.py.
"""

import argparse
import bisect
import re
import sys
from pathlib import Path

from pypdf import PdfReader

MANUAL_NAME = "WinCC V8.1系统手册-脚本（VBS、ANSI-C、VBA）.pdf"
FIRST_PAGE, LAST_PAGE = 173, 362
# A wrapped word leaves a lowercase fragment after a space, for example "HMIGr oupDisplay".
IDENTIFIER = re.compile(r"T\s?ype\s+Identifier\s+in\s+VBS\s+(HMI[A-Za-z]*(?: [a-z][A-Za-z]*)?)")
DESCRIPTION = re.compile(r"Represents\s+the\s+(?:graphic\s+object\s+|control\s+|object\s+)?[\"“]([^\"”]+)[\"”]")
GROUPS = (
    (173, "standard"),
    (202, "smart"),
    (242, "windows"),
    (259, "tube"),
    (262, "controls"),
    (360, "customized"),
    (362, "group"),
)


def group_of(page: int, identifier: str = "") -> str:
    # The Tube Arc description begins one page after the bookmark where the controls group starts.
    if identifier.startswith("HMITube"):
        return "tube"
    result = ""
    for first, name in GROUPS:
        if page >= first:
            result = name
    return result


def find_identifier(text: str) -> str | None:
    match = IDENTIFIER.search(" ".join(text.split()))
    return match.group(1).replace(" ", "") if match else None


def squash(name: str) -> str:
    return re.sub(r"[^a-z0-9]", "", name.casefold())


def find_description(text: str) -> str | None:
    match = DESCRIPTION.search(" ".join(text.split()))
    return tidy_name(match.group(1).strip()) if match else None


def tidy_name(name: str) -> str:
    """Rejoin words that the PDF text layer split, such as "OnlineT rendControl" or "Contr ol"."""
    words = name.split(" ")
    result = [words[0]]
    for word in words[1:]:
        previous = result[-1]
        camel_break = word[0].islower() and re.search(r"[A-Z]", previous[1:]) is not None
        stub_break = word.islower() and len(word) <= 2 and previous[-1].islower()
        if camel_break or stub_break:
            result[-1] = previous + word
        else:
            result.append(word)
    return " ".join(result)


def name_type(description: str | None, start_name: str, start: int, page: int, canonical: dict[str, str]) -> str:
    """Prefer the page's own description; match it to a clean index name when they differ only in spacing or case."""
    if description:
        return canonical.get(squash(description), description)
    # The nearest earlier index entry is only trustworthy for a continuation page right after the type's start.
    return start_name if page - start <= 1 else ""


def load_type_starts(index_path: Path) -> list[tuple[int, str]]:
    """ScreenItem:<name> index entries give the first page of each object type."""
    starts = {}
    for line in index_path.read_text(encoding="utf-8").splitlines()[1:]:
        term, _context, _area, pages = line.split("\t")
        if not term.startswith("ScreenItem:") or "Object types" in term:
            continue
        first = int(re.split(r"[-,]", pages)[0])
        if FIRST_PAGE <= first <= LAST_PAGE:
            starts.setdefault(first, term.split(":", 1)[1].strip())
    return sorted(starts.items())


def extract(reader: PdfReader, starts: list[tuple[int, str]]) -> list[tuple[str, str, str, int, int]]:
    first_pages = [page for page, _ in starts]
    canonical = {squash(name): name for _, name in starts}
    rows = []
    seen = set()
    for page in range(FIRST_PAGE, LAST_PAGE + 1):
        text = reader.pages[page - 1].extract_text() or ""
        identifier = find_identifier(text)
        if identifier is None:
            continue
        position = bisect.bisect_right(first_pages, page) - 1
        start, start_name = starts[position] if position >= 0 else (page, "")
        name = name_type(find_description(text), start_name, start, page, canonical)
        if (identifier, name) in seen:
            continue
        seen.add((identifier, name))
        rows.append((identifier, name, group_of(page, identifier), start, page))
    return rows


def main(argv: list[str] | None = None) -> int:
    root = Path(__file__).resolve().parents[1]
    parser = argparse.ArgumentParser(description=__doc__)
    parser.add_argument("--pdf", type=Path, default=root / "manuals" / MANUAL_NAME)
    parser.add_argument("--out-dir", type=Path, default=root / "references")
    args = parser.parse_args(argv)
    try:
        starts = load_type_starts(args.out_dir / "api-index.tsv")
        rows = extract(PdfReader(args.pdf.resolve(strict=True)), starts)
    except (OSError, ValueError) as error:
        print(f"Object type build failed: {error}", file=sys.stderr)
        return 2
    lines = ["type_id\tobject_type\tgroup\tpage"]
    lines += [f"{i}\t{n}\t{g}\t{p}" for i, n, g, _start, p in rows]
    (args.out_dir / "vbs-object-types.tsv").write_text("\n".join(lines) + "\n", encoding="utf-8", newline="\n")
    print(f"vbs-object-types.tsv: {len(rows)} rows")
    return 0


if __name__ == "__main__":
    sys.stdout.reconfigure(encoding="utf-8")
    sys.stderr.reconfigure(encoding="utf-8")
    raise SystemExit(main())
