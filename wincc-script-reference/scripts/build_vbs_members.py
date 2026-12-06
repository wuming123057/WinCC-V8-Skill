# /// script
# requires-python = ">=3.11"
# dependencies = ["pypdf>=5,<8"]
# ///
"""Extract the VBS property and method members (manual pp. 363-1017) into references/vbs-members.tsv.

Each row: name, kind, data type, access, page, object types the page lists under "See also", and a short
description. Read-only on the PDF. Pages are physical PDF pages.
"""

import argparse
import re
import sys
from pathlib import Path

from pypdf import PdfReader

MANUAL_NAME = "WinCC V8.1系统手册-脚本（VBS、ANSI-C、VBA）.pdf"
FIRST_PAGE, LAST_PAGE = 364, 1017

HEADING = re.compile(r"^([A-Za-z_][A-Za-z0-9_]*)\s+(Property|property|Method|method)(?:\s*\([^)]*\))?\s*$")
INTRO = re.compile(r"^(?:Descr?\s?iption|F\s?unction|Usage)\s*(?:of\s+[A-Za-z ]+?\s+Object\s+)?")
SEE_ALSO = "参见"
NOISE = ("系统手册", "WinCC：脚本", "VBS for Creating Procedures", "1.15 VBS Reference")
STUB = re.compile(r"^[A-Za-z]{1,3}$")
HEAD_FRAGMENT = re.compile(r"^[a-z][A-Za-z0-9_]*\s+(?:Property|property|Method|method)\b")
WORD = re.compile(r"^[A-Za-z]{1,16}$")
TYPES = r"LONG|INTEGER|BOOLEAN|BOOL|VARIANT_BOOL|VARIANT|STRING|DOUBLE|BYTE|SHORT|FLOAT|DATE|OBJECT"
TYPED_ACCESS = re.compile(
    rf"\b({TYPES})\b\s*\(?\s*(write-read access|read-write access|read only access|read-only|read only|write only|write-only)",
    re.IGNORECASE,
)
DECLARED_TYPE = re.compile(rf"data type is\s+({TYPES})\b", re.IGNORECASE)
LISTED = re.compile(r"^(?P<name>.+?)\s*\(页\s*\d+\s*\)\s*$")
GENERIC_LINKS = re.compile(r"(Properties|Methods|Objects and Lists|Object \(List\)|Object \(Listing\)|Property|Method)\b")


def normalize_access(text: str) -> str:
    lowered = text.lower()
    if "write-read" in lowered or "read-write" in lowered:
        return "read/write"
    if "write" in lowered and "read" not in lowered:
        return "write"
    return "read"


def clean_lines(text: str) -> list[str]:
    """Drop page furniture and rejoin a word whose first letters were left on the previous line."""
    lines: list[str] = []
    for raw in text.splitlines():
        line = " ".join(raw.split())
        if not line or any(noise in line for noise in NOISE):
            continue
        if lines and STUB.match(lines[-1]) and line[0].islower():
            lines[-1] += line
        elif lines and WORD.match(lines[-1]) and HEAD_FRAGMENT.match(line):
            lines[-1] += line
        else:
            lines.append(line)
    return lines


def is_heading(line: str) -> re.Match | None:
    if "页" in line:
        return None
    return HEADING.match(line)


def parse_page(lines: list[str], page: int) -> list[dict]:
    members = []
    index = 0
    while index < len(lines):
        match = is_heading(lines[index])
        if not match:
            index += 1
            continue
        index += 1
        body = []
        see_also = []
        in_see_also = False
        while index < len(lines) and not is_heading(lines[index]):
            if lines[index] == SEE_ALSO:
                in_see_also = True
            elif in_see_also:
                see_also.append(lines[index])
            else:
                body.append(lines[index])
            index += 1
        members.append({"name": match.group(1), "word": match.group(2), "page": page,
                        "body": body, "see_also": see_also})
    return members


def describe(body: list[str]) -> tuple[str, str, str]:
    joined = " ".join(body)
    summary = INTRO.sub("", joined, count=1).strip()
    summary = re.split(r"(?<=[.!?])\s", summary, maxsplit=1)[0][:110]
    typed = TYPED_ACCESS.search(joined)
    if typed:
        return typed.group(1).upper(), normalize_access(typed.group(2)), summary
    declared = DECLARED_TYPE.search(joined)
    return (declared.group(1).upper() if declared else ""), "", summary


def kind_of(word: str) -> str:
    """Capitalised "Property"/"Method" headings describe the object model; lowercase "property" pages describe a control attribute."""
    if word == "Method" or word == "method":
        return "method"
    return "property" if word == "Property" else "attribute"


def applies_to(see_also: list[str]) -> str:
    merged: list[str] = []
    for line in see_also:
        # A wrapped list entry continues on the next line without its page marker, for example "Pictur" + "e Window (页 214)".
        if merged and "页" not in merged[-1] and line[0].islower():
            merged[-1] += line
        else:
            merged.append(line)
    names = []
    for line in merged:
        listed = LISTED.match(line)
        if not listed:
            continue
        name = listed.group("name")
        if GENERIC_LINKS.search(name) or name in names:
            continue
        names.append(name)
    return ";".join(names[:10])


def extract(reader: PdfReader) -> tuple[list[dict], list[str]]:
    rows, suspect = [], []
    for page in range(FIRST_PAGE, LAST_PAGE + 1):
        lines = clean_lines(reader.pages[page - 1].extract_text() or "")
        for member in parse_page(lines, page):
            data_type, access, summary = describe(member["body"])
            if member["name"][0].islower():
                suspect.append(f"{member['name']} p.{page}")
            rows.append({"name": member["name"], "kind": kind_of(member["word"]), "type": data_type,
                         "access": access, "page": page, "applies_to": applies_to(member["see_also"]),
                         "summary": summary})
    return rows, suspect


def main(argv: list[str] | None = None) -> int:
    root = Path(__file__).resolve().parents[1]
    parser = argparse.ArgumentParser(description=__doc__)
    parser.add_argument("--pdf", type=Path, default=root / "manuals" / MANUAL_NAME)
    parser.add_argument("--out-dir", type=Path, default=root / "references")
    args = parser.parse_args(argv)
    try:
        rows, suspect = extract(PdfReader(args.pdf.resolve(strict=True)))
    except (OSError, ValueError) as error:
        print(f"Member table build failed: {error}", file=sys.stderr)
        return 2
    rows = [row for row in rows if not row["name"][0].islower()]
    lines = ["name\tkind\ttype\taccess\tpage\tapplies_to\tsummary"]
    lines += [
        f"{r['name']}\t{r['kind']}\t{r['type']}\t{r['access']}\t{r['page']}\t{r['applies_to']}\t{r['summary']}"
        for r in rows
    ]
    (args.out_dir / "vbs-members.tsv").write_text("\n".join(lines) + "\n", encoding="utf-8", newline="\n")
    print(f"vbs-members.tsv: {len(rows)} rows; dropped {len(suspect)} headings with truncated names")
    for item in suspect:
        print("  dropped:", item)
    return 0


if __name__ == "__main__":
    sys.stdout.reconfigure(encoding="utf-8")
    sys.stderr.reconfigure(encoding="utf-8")
    raise SystemExit(main())
