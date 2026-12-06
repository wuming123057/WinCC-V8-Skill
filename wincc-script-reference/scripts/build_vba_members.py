# /// script
# requires-python = ">=3.11"
# dependencies = ["pypdf>=5,<8"]
# ///
"""Extract the VBA reference (manual pp. 2225-3212) into two tables under references/.

vba-members.tsv        one row per event, method, property, object and listing page heading.
vba-object-members.tsv which properties, methods and events each object page lists under "See also".

Read-only on the PDF. Pages are physical PDF pages.
"""

import argparse
import re
import sys
from pathlib import Path

from pypdf import PdfReader

MANUAL_NAME = "WinCC V8.1系统手册-脚本（VBS、ANSI-C、VBA）.pdf"
FIRST_PAGE, LAST_PAGE = 2225, 3212
SECTIONS = ((2225, "events"), (2263, "methods"), (2410, "objects"), (2666, "properties"))
NOISE = ("系统手册", "WinCC：脚本", "VBA for Automated Configur", "3.6 VBA Reference")
STUB = re.compile(r"^[A-Za-z]{1,3}$")
WORD = re.compile(r"^[A-Za-z]{1,16}$")
HEADING = re.compile(
    r"^(?P<name>[A-Za-z0-9_]+)(?:\s+(?P<word>Property|property|Method|method|Events?|events?|Object|object)|-(?P<german>Ereignis))"
    r"(?:\s+\((?P<paren>[^)]+)\))?$"
)
HEAD_FRAGMENT = re.compile(r"^[a-z][A-Za-z0-9_]*\s+(?:Property|Method|method|Events?|Object)\b")
INTRO_LABELS = {"description", "function", "usage"}
LABELS = INTRO_LABELS | {"syntax", "parameters", "parameter", "参见", "example:", "example", "vba object name"}
LABEL_MODES = {
    "description": "intro", "function": "intro", "usage": "intro",
    "syntax": "syntax", "parameters": "parameters", "parameter": "parameters",
    "example:": "example", "example": "example", "vba object name": "vba",
}
SEE_ALSO = "参见"
LISTED = re.compile(r"^(?P<name>.+?)\s*\(页\s*(?P<page>\d+)\s*\)$")
MEMBER_LINK = re.compile(r"^(?P<name>[A-Za-z0-9_]+)\s+(?P<kind>Property|Method|Event)$")
OBJECT_LINK = re.compile(r"^(?P<name>[A-Za-z0-9_]+)\s+Object(?:\s+\((?:List|Listing)\))?$")
EXAMPLE_ID = re.compile(r"'\s*VBA\s?(\d+)")
TYPES = r"LONG|INTEGER|BOOLEAN|BOOL|VARIANT_BOOL|VARIANT|STRING|DOUBLE|BYTE|SHORT|FLOAT|DATE|OBJECT"
TYPED_ACCESS = re.compile(
    rf"\b({TYPES})\b\s*\(?\s*(write-read access|read-write access|read only access|read-only|read only|write only|write-only)",
    re.IGNORECASE,
)
SENTENCE_END = re.compile(r"(?<=[.!?])\s")
SYNTAX_START = re.compile(r"^(?:Expr(?:ession)?\b|[A-Za-z_<][\w<>]*\()")


def section_of(page: int) -> str:
    result = ""
    for first, name in SECTIONS:
        if page >= first:
            result = name
    return result


def normalize_access(text: str) -> str:
    lowered = text.lower()
    if "write-read" in lowered or "read-write" in lowered:
        return "read/write"
    if "write" in lowered and "read" not in lowered:
        return "write"
    return "read"


HEADING_WORDS = ("Property", "Method", "Object", "Events", "Event")


def repair_heading_words(line: str) -> str:
    """Undo "Pr operty" style breaks inside the trailing heading word."""
    for word in HEADING_WORDS:
        for cut in range(1, len(word)):
            line = re.sub(rf"(?<=\S) {word[:cut]} {word[cut:]}$", f" {word}", line)
    return line


def joins_heading_word(previous: str, line: str) -> bool:
    """"Size Pr" + "operty": the previous line ends with the first letters of a heading word."""
    for word in HEADING_WORDS:
        for cut in range(1, len(word)):
            if previous.endswith(f" {word[:cut]}") and line == word[cut:]:
                return True
    return False


def clean_lines(text: str) -> list[str]:
    """Drop page furniture and rejoin words whose first letters were left on the previous line."""
    lines: list[str] = []
    for raw in text.splitlines():
        line = repair_heading_words(" ".join(raw.split()))
        if not line or any(noise in line for noise in NOISE):
            continue
        if lines and STUB.match(lines[-1]) and line[0].islower():
            lines[-1] += line
        elif lines and joins_heading_word(lines[-1], line):
            lines[-1] += line
        elif lines and WORD.match(lines[-1]) and HEAD_FRAGMENT.match(line):
            lines[-1] += line
        elif lines and WORD.match(lines[-1]) and (lines[-1] + line).lower() in LABELS:
            lines[-1] += line
        else:
            lines.append(line)
    return [repair_heading_words(line) for line in lines]


def heading_at(lines: list[tuple[int, str]], index: int) -> re.Match | None:
    """A heading is a whole line followed by "Description" (or a similar label), which excludes prose and sub-headings.

    Event pages are the exception: their heading is followed directly by the handler signature.
    """
    line = lines[index][1]
    if "页" in line or index + 1 >= len(lines):
        return None
    match = HEADING.match(line)
    if not match:
        return None
    following = lines[index + 1][1]
    if following.lower() in INTRO_LABELS or following.lower() == "vba object name":
        return match
    if (match.group("german") or match.group("word").lower().startswith("event")) and "(" in following:
        return match
    return None


def kind_of(match: re.Match) -> str:
    if match.group("german"):
        return "event"
    word = match.group("word").lower()
    if word == "method":
        return "method"
    if word.startswith("event"):
        return "event"
    if word == "property":
        return "property"
    return "listing" if match.group("paren") in ("Listing", "List") else "object"


def first_sentence(lines: list[str]) -> str:
    return SENTENCE_END.split(" ".join(lines), maxsplit=1)[0][:110]


def parse_blocks(lines: list[tuple[int, str]]) -> list[dict]:
    """Parse (page, text) lines in reading order. A "See also" list can run onto the next page, so the whole range is one stream."""
    blocks = []
    index = 0
    while index < len(lines):
        match = heading_at(lines, index)
        if not match:
            index += 1
            continue
        page = lines[index][0]
        index += 1
        block = {"match": match, "page": page, "body": [], "see_also": [], "syntax": [], "vba_name": []}
        mode = "intro"
        while index < len(lines) and not heading_at(lines, index):
            line = lines[index][1]
            index += 1
            lowered = line.lower()
            label_mode = LABEL_MODES.get(lowered) or ("see" if line == SEE_ALSO else None)
            if label_mode:
                mode = label_mode
            elif mode == "see":
                block["see_also"].append(line)
            elif mode == "syntax":
                if lowered.startswith(("expression", "necessary", "parameters")) and block["syntax"] and block["syntax"][-1].count("(") <= block["syntax"][-1].count(")"):
                    mode = "after-syntax"
                    block["body"].append(line)
                else:
                    block["syntax"].append(line)
            elif mode == "vba":
                block["vba_name"].append(line)
            else:
                block["body"].append(line)
        blocks.append(block)
    return blocks


def vba_object_name(parts: list[str]) -> str:
    """The name printed under "VBA Object Name", for example "HMICircle". A wrapped line keeps its printed words."""
    joined = "".join(parts[:2]) if len(parts) > 1 and parts[1][:1].islower() else (parts[0] if parts else "")
    match = re.match(r"(HMI[A-Za-z0-9]*(?: [a-z]+)?)", joined)
    return match.group(1) if match else ""


def merge_wrapped(entries: list[str]) -> list[str]:
    """See-also entries wrap like "Pictur" + "e Window (页 214)"."""
    merged: list[str] = []
    for line in entries:
        if merged and "页" not in merged[-1] and line[:1].islower():
            merged[-1] += line
        else:
            merged.append(line)
    return merged


def object_links(see_also: list[str]) -> list[str]:
    names = []
    for entry in merge_wrapped(see_also):
        listed = LISTED.match(entry)
        link = OBJECT_LINK.match(listed.group("name")) if listed else None
        if link and link.group("name") not in names:
            names.append(link.group("name"))
    return names


def member_links(see_also: list[str]) -> list[tuple[str, str, int]]:
    members = []
    for entry in merge_wrapped(see_also):
        listed = LISTED.match(entry)
        link = MEMBER_LINK.match(listed.group("name")) if listed else None
        if link:
            members.append((link.group("name"), link.group("kind").lower(), int(listed.group("page"))))
    return members


def pick_syntax(lines: list[str]) -> str:
    """The first signature in the syntax block, skipping a leading note; parentheses are balanced across wrapped lines."""
    start = next((i for i, line in enumerate(lines) if SYNTAX_START.match(line)), None)
    if start is None:
        return ""
    collected, depth = [], 0
    for line in lines[start:]:
        collected.append(line)
        depth += line.count("(") - line.count(")")
        if depth <= 0 and not re.fullmatch(r"Expr", line):
            break
    return re.sub(r"\bExpr\s+ession", "Expression", " ".join(collected)).strip()[:160]


def describe(block: dict) -> dict:
    match = block["match"]
    body = " ".join(block["body"])
    typed = TYPED_ACCESS.search(body)
    kind = kind_of(match)
    return {
        "name": match.group("name"),
        "kind": kind,
        "qualifier": match.group("paren") or "" if kind in ("method", "event") else "",
        "page": block["page"],
        "section": section_of(block["page"]),
        "syntax": pick_syntax(block["syntax"]),
        "type": typed.group(1).upper() if typed else "",
        "access": normalize_access(typed.group(2)) if typed else "",
        "vba_name": vba_object_name(block["vba_name"]) if kind in ("object", "listing") else "",
        "objects": ";".join(object_links(block["see_also"])[:10]) if kind in ("property", "method", "event") else "",
        "examples": ",".join(f"VBA{n}" for n in list(dict.fromkeys(EXAMPLE_ID.findall(body)))[:6]),
        "summary": first_sentence(block["body"]),
    }


def extract(reader: PdfReader) -> tuple[list[dict], list[tuple[str, str, str, int]]]:
    lines: list[tuple[int, str]] = []
    for page in range(FIRST_PAGE, LAST_PAGE + 1):
        lines.extend((page, line) for line in clean_lines(reader.pages[page - 1].extract_text() or ""))
    rows, object_members = [], []
    for block in parse_blocks(lines):
        row = describe(block)
        if row["name"][:1].islower() and len(row["name"]) < 5:
            continue  # a heading cut by a line break, for example "heme" from "GlobalColorScheme"
        rows.append(row)
        if row["kind"] in ("object", "listing"):
            object_members.extend(
                (row["name"], name, kind, member_page) for name, kind, member_page in member_links(block["see_also"])
            )
    return rows, object_members


def main(argv: list[str] | None = None) -> int:
    root = Path(__file__).resolve().parents[1]
    parser = argparse.ArgumentParser(description=__doc__)
    parser.add_argument("--pdf", type=Path, default=root / "manuals" / MANUAL_NAME)
    parser.add_argument("--out-dir", type=Path, default=root / "references")
    args = parser.parse_args(argv)
    try:
        rows, object_members = extract(PdfReader(args.pdf.resolve(strict=True)))
    except (OSError, ValueError) as error:
        print(f"VBA member table build failed: {error}", file=sys.stderr)
        return 2
    columns = ("name", "kind", "qualifier", "page", "section", "syntax", "type", "access", "vba_name", "objects", "examples", "summary")
    lines = ["\t".join(columns)] + ["\t".join(str(row[c]) for c in columns) for row in rows]
    (args.out_dir / "vba-members.tsv").write_text("\n".join(lines) + "\n", encoding="utf-8", newline="\n")
    pairs = ["object\tmember\tkind\tpage"] + [f"{o}\t{m}\t{k}\t{p}" for o, m, k, p in object_members]
    (args.out_dir / "vba-object-members.tsv").write_text("\n".join(pairs) + "\n", encoding="utf-8", newline="\n")
    counts = {kind: sum(1 for r in rows if r["kind"] == kind) for kind in ("property", "method", "event", "object", "listing")}
    print(f"vba-members.tsv: {len(rows)} rows {counts}; vba-object-members.tsv: {len(object_members)} rows")
    return 0


if __name__ == "__main__":
    sys.stdout.reconfigure(encoding="utf-8")
    sys.stderr.reconfigure(encoding="utf-8")
    raise SystemExit(main())
