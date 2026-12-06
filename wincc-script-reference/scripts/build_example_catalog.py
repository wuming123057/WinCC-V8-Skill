# /// script
# requires-python = ">=3.11"
# dependencies = ["pypdf>=5,<8"]
# ///
"""Scan the reference and example ranges of the PDF for code-bearing pages.

Writes references/examples-catalog.tsv (page pointers only, no code body). Read-only on the PDF.
Needs references/manual-toc.tsv and references/api-index.tsv from build_api_index.py.
"""

import argparse
import re
import sys
from pathlib import Path

from pypdf import PdfReader

import build_api_index as index

SCAN_RANGES = ((13, 1020), (1021, 1063), (1066, 2064), (2065, 3308))
MIN_CODE_LINES = 4
MAX_APIS = 12
STOP_TERMS = {"Dim", "Set", "End", "Sub", "Then", "Else", "Next", "True", "False", "Call", "With", "Nothing", "Option", "Explicit"}

VB_LINE = re.compile(
    r"^\s*(Sub |End Sub|Function |End Function|Dim |Set |Call |If .+ Then|End If|Else$|ElseIf |For |Next|Do |Loop|"
    r"Select Case|End Select|With |End With|On Error|ReDim |Const |Option Explicit|MsgBox|Trace |Public |Private )"
    r"|^\s*[A-Za-z_]\w*(\.\w+)+\s*=\s*\S|^\s*[A-Za-z_]\w*(\.\w+)+\s*$"
    r"|HMIRuntime\.|ScreenItems\(|ActiveDocument|HMIObjects|\bAs HMI\w+"
)
EXAMPLE_ID = re.compile(r"^\s*'\s*(VBS|VBA)\s?(\d+)\s*$", re.MULTILINE)
C_LINE = re.compile(
    r"^\s*#\s*(include|pragma|define)|;\s*$|^\s*[{}]\s*$|^\s*(int|char|BOOL|DWORD|double|float|void|short|LPSTR|if|for|while|return)\b"
    r"|\b(GetTag|SetTag)\w*\(|\bprintf\("
)
IDENT = re.compile(r"[A-Za-z_][A-Za-z0-9_]{3,}")


def language_of(area: str) -> str | None:
    if area.startswith("vbs"):
        return "vbs"
    if area.startswith("c-"):
        return "c"
    if area.startswith("vba"):
        return "vba"
    return None


def load_sections(toc_path: Path) -> list[tuple[int, int, int, str]]:
    rows = []
    for line in toc_path.read_text(encoding="utf-8").splitlines()[1:]:
        level, start, end, title = line.split("\t", 3)
        rows.append((int(level), int(start), int(end), title))
    return rows


def deepest_section(sections, page: int) -> str:
    best = ("", -1)
    for level, start, end, title in sections:
        if start <= page <= end and level >= best[1]:
            best = (title, level)
    return best[0]


def load_documented_terms(index_path: Path) -> dict[str, set[str]]:
    terms: dict[str, set[str]] = {"vbs": set(), "c": set(), "vba": set()}
    for line in index_path.read_text(encoding="utf-8").splitlines()[1:]:
        term, _context, area, _pages = line.split("\t")
        language = language_of(area)
        tail = term.rsplit(":", 1)[-1].strip()
        if language and " " not in tail and len(tail) >= 4 and tail not in STOP_TERMS and area.endswith(("reference", "functions")):
            terms[language].add(tail)
    return terms


def code_lines(text: str, language: str) -> list[str]:
    pattern = C_LINE if language == "c" else VB_LINE
    return [line.strip() for line in text.splitlines() if pattern.search(line)]


TITLE = re.compile(
    r"^(Example: .{3,80}|[A-Za-z][\w .:()/,-]{1,70}? (example|Method|Property|Object|Event|Object \(List\)|Object \(Listing\)|Listing))$"
)
MAX_TITLES = 6


def titles_of(text: str) -> list[str]:
    titles: list[str] = []
    for line in text.splitlines():
        line = " ".join(line.split())
        if TITLE.match(line) and line not in titles:
            titles.append(line)
    return titles[:MAX_TITLES]


def scan(reader: PdfReader, sections, documented) -> list[dict]:
    rows = []
    for first, last in SCAN_RANGES:
        for page in range(first, min(last, len(reader.pages)) + 1):
            language = language_of(index.area_of(page))
            if language is None:
                continue
            text = reader.pages[page - 1].extract_text() or ""
            lines = code_lines(text, language)
            ids = [f"{kind}{number}" for kind, number in EXAMPLE_ID.findall(text)]
            if len(lines) < MIN_CODE_LINES and not ids:
                continue
            seen: list[str] = []
            for line in lines:
                for name in IDENT.findall(line):
                    if name in documented[language] and name not in seen:
                        seen.append(name)
            rows.append(
                {
                    "page": page,
                    "language": language,
                    "section": deepest_section(sections, page),
                    "titles": "; ".join(titles_of(text)),
                    "all_apis": seen,
                    "ids": ",".join(ids),
                    "code_lines": len(lines),
                }
            )
    rank_apis_by_rarity(rows)
    return rows


def rank_apis_by_rarity(rows: list[dict]) -> None:
    """Boilerplate such as ActiveDocument appears on most pages; list the distinguishing APIs first."""
    frequency: dict[tuple[str, str], int] = {}
    for row in rows:
        for name in row["all_apis"]:
            key = (row["language"], name)
            frequency[key] = frequency.get(key, 0) + 1
    for row in rows:
        ordered = sorted(row["all_apis"], key=lambda name: frequency[(row["language"], name)])
        row["apis"] = ",".join(ordered[:MAX_APIS])


def main(argv: list[str] | None = None) -> int:
    root = Path(__file__).resolve().parents[1]
    parser = argparse.ArgumentParser(description=__doc__)
    parser.add_argument("--pdf", type=Path, default=root / "manuals" / index.MANUAL_NAME)
    parser.add_argument("--out-dir", type=Path, default=root / "references")
    args = parser.parse_args(argv)
    try:
        sections = load_sections(args.out_dir / "manual-toc.tsv")
        documented = load_documented_terms(args.out_dir / "api-index.tsv")
        rows = scan(PdfReader(args.pdf.resolve(strict=True)), sections, documented)
    except (OSError, ValueError) as error:
        print(f"Example catalog build failed: {error}", file=sys.stderr)
        return 2
    lines = ["page\tlanguage\tsection\ttitles\tapis\tids\tcode_lines"]
    lines += [
        f"{r['page']}\t{r['language']}\t{r['section']}\t{r['titles']}\t{r['apis']}\t{r['ids']}\t{r['code_lines']}"
        for r in rows
    ]
    (args.out_dir / "examples-catalog.tsv").write_text("\n".join(lines) + "\n", encoding="utf-8", newline="\n")
    counts = {lang: sum(1 for r in rows if r["language"] == lang) for lang in ("vbs", "c", "vba")}
    print(f"examples-catalog.tsv: {len(rows)} pages {counts}")
    return 0


if __name__ == "__main__":
    sys.stdout.reconfigure(encoding="utf-8")
    sys.stderr.reconfigure(encoding="utf-8")
    raise SystemExit(main())
