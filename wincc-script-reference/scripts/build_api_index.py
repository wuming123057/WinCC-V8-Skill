# /// script
# requires-python = ">=3.11"
# dependencies = ["pypdf>=5,<8"]
# ///
"""Rebuild the bounded lookup tables from the PDF bookmarks and the printed index.

Writes references/manual-toc.tsv and references/api-index.tsv. Read-only on the PDF.
"""

import argparse
import re
import sys
from pathlib import Path

from pypdf import PdfReader

MANUAL_NAME = "WinCC V8.1系统手册-脚本（VBS、ANSI-C、VBA）.pdf"
INDEX_FIRST_PAGE = 3309
# Left-column x origin of the index pages by parity of the physical page; the right column is 262.2 pt further.
LEFT_ORIGIN = {0: 42.5, 1: 56.7}
RIGHT_OFFSET = 262.2
INDENT_STEP = 14.2
FOOTER_Y = 60

AREAS = (
    (13, "vbs-guide"),
    (128, "vbs-reference"),
    (1021, "vbs-examples"),
    (1064, "vbs-basics"),
    (1065, "c-guide"),
    (1149, "c-standard-functions"),
    (1357, "c-internal-functions"),
    (1951, "c-examples"),
    (2037, "c-lists"),
    (2048, "c-structures"),
    (2065, "vba-guide"),
    (2217, "vba-reference"),
    (3213, "vba-other-editors"),
    (3309, "manual-index"),
)
ENTRY = re.compile(r"^(?P<name>.*?),\s*(?P<pages>\d+(?:\s*,\s*\d+)*)\s*,?$")
NUMBERS_ONLY = re.compile(r"^\d[\d,\s]*$")


def area_of(page: int) -> str:
    result = "front-matter"
    for first, name in AREAS:
        if page >= first:
            result = name
    return result


def collapse_pages(pages: list[int]) -> str:
    ranges = []
    for page in sorted(set(pages)):
        if ranges and page == ranges[-1][1] + 1:
            ranges[-1][1] = page
        else:
            ranges.append([page, page])
    return ",".join(str(a) if a == b else f"{a}-{b}" for a, b in ranges)


def fragments_to_lines(fragments: list[tuple[float, float, str]]) -> list[tuple[float, str]]:
    """Join same-baseline fragments (already in reading order) into (x, text) lines."""
    lines: list[list] = []
    last_y = None
    for x, y, text in fragments:
        if y < FOOTER_Y or not text.strip():
            continue
        text = text.replace("\n", "")
        if lines and y == last_y:
            lines[-1][1] += text
        else:
            lines.append([x, text])
        last_y = y
    return [(x, text) for x, text in lines if text.strip() != "索引"]


def line_level(x: float, page: int) -> int:
    origin = LEFT_ORIGIN[page % 2]
    base = origin + RIGHT_OFFSET if x >= origin + 200 else origin
    level = round((x - base) / INDENT_STEP)
    if not 0 <= level <= 4:
        raise ValueError(f"Unexpected index indentation x={x} on page {page}; the layout constants need review.")
    return level


def parse_entries(lines: list[tuple[int, int, str]]) -> list[dict]:
    """Turn (page, level, text) lines in reading order into index entries with their parent context."""
    merged: list[list] = []
    for page, level, text in lines:
        text = re.sub(r"\s+", " ", text.replace("\xa0", " ")).strip()
        if not text:
            continue
        if merged and NUMBERS_ONLY.match(text):
            merged[-1][2] += " " + text
        else:
            merged.append([page, level, text])

    entries = []
    stack: list[str] = []
    for page, level, text in merged:
        if level == 0 and len(text) == 1 and text.isalpha():
            stack.clear()
            continue
        match = ENTRY.match(text)
        name = match["name"].strip() if match else text
        del stack[level:]
        stack.extend([""] * (level - len(stack)))
        context = " > ".join(part for part in stack if part)
        stack.append(name)
        if match:
            pages = [int(value) for value in re.findall(r"\d+", match["pages"])]
            entries.append({"term": name, "context": context, "pages": pages})
    return entries


def extract_index(reader: PdfReader) -> list[dict]:
    lines = []
    for page in range(INDEX_FIRST_PAGE, len(reader.pages) + 1):
        fragments = []

        def visit(text, cm, tm, _font, _size):
            if text.strip():
                x = cm[0] * tm[4] + cm[2] * tm[5] + cm[4]
                y = cm[1] * tm[4] + cm[3] * tm[5] + cm[5]
                fragments.append((round(x, 1), round(y, 1), text))

        reader.pages[page - 1].extract_text(visitor_text=visit)
        for x, text in fragments_to_lines(fragments):
            lines.append((page, line_level(x, page), text))
    return parse_entries(lines)


def extract_toc(reader: PdfReader) -> list[tuple[int, int, int, str]]:
    flat = []

    def walk(items, depth):
        for item in items:
            if isinstance(item, list):
                walk(item, depth + 1)
            else:
                flat.append((depth, reader.get_destination_page_number(item) + 1, " ".join(item.title.split())))

    walk(reader.outline, 0)
    total = len(reader.pages)
    rows = []
    for position, (depth, start, title) in enumerate(flat):
        end = total
        for later_depth, later_start, _ in flat[position + 1:]:
            if later_depth <= depth:
                end = max(start, later_start if later_start == start else later_start - 1)
                break
        rows.append((depth, start, end, title))
    return rows


def write_tables(source: Path, out_dir: Path) -> tuple[int, int]:
    reader = PdfReader(source)
    toc = extract_toc(reader)
    entries = extract_index(reader)
    out_dir.mkdir(parents=True, exist_ok=True)

    toc_lines = ["level\tstart\tend\ttitle"]
    toc_lines += [f"{depth}\t{start}\t{end}\t{title}" for depth, start, end, title in toc]
    (out_dir / "manual-toc.tsv").write_text("\n".join(toc_lines) + "\n", encoding="utf-8", newline="\n")

    entries.sort(key=lambda e: (e["term"].casefold(), e["context"].casefold(), e["pages"]))
    index_lines = ["term\tcontext\tarea\tpages"]
    for entry in entries:
        area = area_of(entry["pages"][0])
        index_lines.append(f"{entry['term']}\t{entry['context']}\t{area}\t{collapse_pages(entry['pages'])}")
    (out_dir / "api-index.tsv").write_text("\n".join(index_lines) + "\n", encoding="utf-8", newline="\n")
    return len(toc), len(entries)


def main(argv: list[str] | None = None) -> int:
    root = Path(__file__).resolve().parents[1]
    parser = argparse.ArgumentParser(description=__doc__)
    parser.add_argument("--pdf", type=Path, default=root / "manuals" / MANUAL_NAME)
    parser.add_argument("--out-dir", type=Path, default=root / "references")
    args = parser.parse_args(argv)
    try:
        toc_count, entry_count = write_tables(args.pdf.resolve(strict=True), args.out_dir)
    except (OSError, ValueError) as error:
        print(f"Index build failed: {error}", file=sys.stderr)
        return 2
    print(f"manual-toc.tsv: {toc_count} rows; api-index.tsv: {entry_count} entries")
    return 0


if __name__ == "__main__":
    sys.stdout.reconfigure(encoding="utf-8")
    sys.stderr.reconfigure(encoding="utf-8")
    raise SystemExit(main())
