# /// script
# requires-python = ">=3.11"
# dependencies = ["pypdf>=5,<8"]
# ///
"""Extract ANSI-C function signatures from manual pp. 1149-1950 into references/c-functions.tsv.

Each row: name, return type, parameters, page, section (standard/internal group), example page, short description.
Read-only on the PDF. Pages are physical PDF pages.
"""

import argparse
import re
import sys
from pathlib import Path

from pypdf import PdfReader

MANUAL_NAME = "WinCC V8.1系统手册-脚本（VBS、ANSI-C、VBA）.pdf"
FIRST_PAGE, LAST_PAGE = 1150, 1950
INTERNAL_START = 1357
NOISE = ("系统手册", "WinCC：脚本", "ANSI-C for Creating Functions", "2.15 ANSI-C function descriptions")
STUB = re.compile(r"^[A-Za-z]{1,3}$")
IDENT = re.compile(r"^[A-Za-z_][A-Za-z0-9_]*$")
GROUP_MARK = re.compile(r"^(.{2,40}?) - short description$")
NUMBERED_GROUP = re.compile(r"^2\.15\.[23]\.\d+\s+(.{2,40})$")
SIGNATURE_LINE = re.compile(r"^(?P<ret>[A-Za-z_][\w \*]*?[ \*])(?P<name>[A-Za-z_]\w*)\s*\((?P<params>[^()\"]*)\)\s*;?$")
EXAMPLE_REF = re.compile(r"^(?P<name>\w+) example\s*\(页\s*(?P<page>\d+)\s*\)$")
LABELS = {"syntax", "parameters", "parameter", "return value", "description", "参见"}
KNOWN_TYPES = [
    "BOOL", "BYTE", "WORD", "DWORD", "SHORT", "LONG", "char", "char*", "short", "short int", "int", "long", "long int",
    "unsigned char", "unsigned short", "unsigned short int", "unsigned int", "unsigned long", "unsigned long int",
    "float", "double", "void", "void*", "LPSTR", "LPCTSTR", "Tag", "COLORREF",
]
TYPE_BY_COMPACT = {t.replace(" ", ""): t for t in KNOWN_TYPES}


def clean_lines(text: str) -> list[str]:
    """Drop page furniture and rejoin words split across lines."""
    lines: list[str] = []
    for raw in text.splitlines():
        line = " ".join(raw.split())
        if not line or any(noise in line for noise in NOISE):
            continue
        if lines and STUB.match(lines[-1]) and line[0].islower() and not line.casefold().startswith(lines[-1].casefold()):
            lines[-1] += line
        elif lines and re.search(r"\s[A-Za-z]{1,3}$", lines[-1]) and line[0].islower() and SIGNATURE_LINE.match(lines[-1] + line):
            lines[-1] += line
        elif lines and joins_group_mark(lines[-1], line):
            lines[-1] += line
        else:
            lines.append(line)
    return lines


def joins_group_mark(previous: str, line: str) -> bool:
    """A "<Group> - short description" line can be cut anywhere: "Color - shor" + "t description"."""
    if GROUP_MARK.match(line):
        # A lone fragment before a lowercase-started mark ("Geome" + "try - short description") but not the
        # repeated lowercase heading that precedes the real mark ("tag" then "tag - short description").
        lone = re.fullmatch(r"[A-Za-z]{1,16}", previous) is not None
        return lone and line[0].islower() and not line.casefold().startswith(previous.casefold())
    return GROUP_MARK.match(previous + line) is not None


def normalize_signature(name: str, text: str) -> tuple[str, str, str] | None:
    """Split "<return type> name(<parameters>)" and undo line-break damage in the name and in the type.

    The third item is the name printed on the syntax line when it differs from the heading (the manual has such
    cases, for example a heading "GetTextListSort" over the syntax "GetTextListSortType(...)"), else an empty string.
    """
    text = " ".join(text.split())
    if "(" not in text:
        return None
    position = text.index("(")
    prefix, rest = text[:position].rstrip(), text[position:]
    end = len(prefix)
    for char in reversed(name):
        while end > 0 and prefix[end - 1] == " ":
            end -= 1
        if end == 0 or prefix[end - 1].casefold() != char.casefold():
            end = -1
            break
        end -= 1
    alias = ""
    if end < 0:
        printed = re.search(r"([A-Za-z_]\w*)$", prefix)
        if not printed:
            return None
        lowered, heading = printed.group(1).casefold(), name.casefold()
        if not (lowered.startswith(heading) or heading.startswith(lowered)):
            return None
        alias = printed.group(1)
        end = len(prefix) - len(alias)
    return_type = prefix[:end].strip()
    return_type = TYPE_BY_COMPACT.get(return_type.replace(" ", ""), return_type)
    params = rest[1:].rsplit(")", 1)[0].strip()
    # A wrapped parameter list can glue the type to the name: "long intlForeColor".
    params = re.sub(r"\b(int|long|short|char)(?=[a-z][A-Z])", r"\1 ", params)
    return return_type, params, alias


def group_name(line: str) -> str | None:
    match = NUMBERED_GROUP.match(line) or GROUP_MARK.match(line)
    return match.group(1).strip() if match else None


def is_function_heading(lines: list[tuple[int, str]], index: int) -> bool:
    return (
        IDENT.match(lines[index][1]) is not None
        and index + 1 < len(lines)
        and lines[index + 1][1] == "Function"
    )


def is_signature_heading(lines: list[tuple[int, str]], index: int) -> bool:
    """Standard functions (before p. 1357) print the signature itself as the heading, without a Syntax label."""
    page, text = lines[index]
    return page < INTERNAL_START and "页" not in text and SIGNATURE_LINE.match(text) is not None


def is_heading(lines: list[tuple[int, str]], index: int) -> bool:
    return is_function_heading(lines, index) or is_signature_heading(lines, index) or group_name(lines[index][1]) is not None


def read_example(current: str, name: str) -> int | None:
    reference = EXAMPLE_REF.match(current)
    return int(reference.group("page")) if reference and reference.group("name") == name else None


def parse_labelled(lines: list[tuple[int, str]], index: int) -> tuple[dict | None, int]:
    """Style 1: the name, then "Function", a description and a Syntax block. The name may be split over two lines."""
    page, line = lines[index]
    candidates = [line]
    if index > 0 and re.fullmatch(r"[A-Za-z]{1,16}", lines[index - 1][1]) and line[0].islower():
        candidates.append(lines[index - 1][1] + line)
    cursor = index + 2
    summary, syntax, examples, mode = [], [], {}, "summary"
    while cursor < len(lines):
        # The syntax block of a standard function is itself a signature line, so it must not end the block.
        if is_function_heading(lines, cursor) or group_name(lines[cursor][1]):
            break
        if mode != "syntax" and is_signature_heading(lines, cursor):
            break
        current = lines[cursor][1]
        lowered = current.lower()
        if lowered in LABELS:
            mode = lowered
        elif mode == "summary":
            summary.append(current)
        elif mode == "syntax":
            syntax.append(current)
        elif mode == "参见":
            for name in candidates:
                found = read_example(current, name)
                if found:
                    examples[name] = found
        cursor += 1
    for name in reversed(candidates):
        signature = normalize_signature(name, " ".join(syntax))
        if signature:
            note = f" (syntax line names it {signature[2]})" if signature[2] else ""
            return {"name": name, "ret": signature[0], "params": signature[1], "page": page,
                    "example": examples.get(name, ""), "summary": first_sentence(summary) + note}, cursor
    return None, cursor


def parse_signature_style(lines: list[tuple[int, str]], index: int) -> tuple[dict, int]:
    """Style 2: the signature line is the heading; "Function" introduces the description later."""
    page, line = lines[index]
    match = SIGNATURE_LINE.match(line)
    cursor = index + 1
    summary, mode = [], ""
    while cursor < len(lines) and not is_heading(lines, cursor):
        current = lines[cursor][1]
        lowered = current.lower()
        if lowered in LABELS or lowered == "function":
            mode = lowered
        elif mode == "function":
            summary.append(current)
        cursor += 1
    return {"name": match.group("name"), "ret": TYPE_BY_COMPACT.get(match.group("ret").replace(" ", ""), match.group("ret").strip()),
            "params": match.group("params").strip(), "page": page, "example": "",
            "summary": first_sentence(summary)}, cursor


def first_sentence(lines: list[str]) -> str:
    return re.split(r"(?<=[.!?])\s", " ".join(lines), maxsplit=1)[0][:110]


def parse_functions(lines: list[tuple[int, str]]) -> list[dict]:
    """Parse (page, text) lines in reading order; a function belongs to the page of its heading."""
    rows = []
    section = "Standard functions"
    index = 0
    while index < len(lines):
        section = group_name(lines[index][1]) or section
        if is_function_heading(lines, index):
            row, index = parse_labelled(lines, index)
        elif is_signature_heading(lines, index):
            row, index = parse_signature_style(lines, index)
        else:
            index += 1
            continue
        if row:
            row["section"] = section
            rows.append(row)
    return rows


def extract(reader: PdfReader) -> list[dict]:
    lines: list[tuple[int, str]] = []
    for page in range(FIRST_PAGE, LAST_PAGE + 1):
        lines.extend((page, line) for line in clean_lines(reader.pages[page - 1].extract_text() or ""))
    return parse_functions(lines)


def main(argv: list[str] | None = None) -> int:
    root = Path(__file__).resolve().parents[1]
    parser = argparse.ArgumentParser(description=__doc__)
    parser.add_argument("--pdf", type=Path, default=root / "manuals" / MANUAL_NAME)
    parser.add_argument("--out-dir", type=Path, default=root / "references")
    args = parser.parse_args(argv)
    try:
        rows = extract(PdfReader(args.pdf.resolve(strict=True)))
    except (OSError, ValueError) as error:
        print(f"C function table build failed: {error}", file=sys.stderr)
        return 2
    lines = ["name\treturn_type\tparameters\tpage\tsection\texample_page\tsummary"]
    for r in rows:
        group = ("internal: " if r["page"] >= INTERNAL_START else "standard: ") + r["section"]
        lines.append(f"{r['name']}\t{r['ret']}\t{r['params']}\t{r['page']}\t{group}\t{r['example']}\t{r['summary']}")
    (args.out_dir / "c-functions.tsv").write_text("\n".join(lines) + "\n", encoding="utf-8", newline="\n")
    print(f"c-functions.tsv: {len(rows)} rows")
    return 0


if __name__ == "__main__":
    sys.stdout.reconfigure(encoding="utf-8")
    sys.stderr.reconfigure(encoding="utf-8")
    raise SystemExit(main())
