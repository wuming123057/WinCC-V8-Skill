# /// script
# requires-python = ">=3.11"
# dependencies = ["pypdf>=5,<8"]
# ///
"""Extract "VBA in Other WinCC Editors" (manual pp. 3213-3308) into three tables under references/.

vba-editor-functions.tsv   the HMIGO functions of Tag Management, Tag Logging, Text Library and Alarm Logging.
vba-editor-properties.tsv  the HMIGO object properties from the "Object property / Description / Read/Write" tables.
vba-editor-enums.tsv       enumeration values with their numbers, where the manual prints them.

Read-only on the PDF. Pages are physical PDF pages.
"""

import argparse
import os
import re
import sys
from pathlib import Path

from pypdf import PdfReader

import build_vba_members as base

MANUAL_NAME = base.MANUAL_NAME
FIRST_PAGE, LAST_PAGE = 3213, 3308
EDITORS = ((3213, "general"), (3215, "tag-management"), (3231, "tag-logging"), (3274, "text-library"), (3291, "alarm-logging"))
FUNCTION_HEADING = re.compile(r"^(?P<name>[A-Za-z0-9_]+)\s+(?:Function|function)$")
PARAM_ROW = re.compile(r"^(?P<name>\w+)\s+\((?P<type>[A-Za-z][A-Za-z0-9_]*)\)\s*(?P<text>.*)$")
ENUM_TYPE = re.compile(r"^HMIGO_[A-Z0-9_]+$")
ENUM_VALUE = re.compile(
    r"^[•\s]*(?P<value>[A-Z][A-Z0-9]*_[A-Z0-9_a-z]*)(?:\s*\((?P<number>-?(?:\d+|&H[0-9A-Fa-f]+))\))?[:\s]*"
)
TABLE_HEADER = "Object property Description"
HEADER_TAIL = {"write", "w", "rite", "is used in", "read/", "read/write"}
ROW_END = re.compile(r"\b(?:Yes|yes)/(?:no|yes)(?P<used>\s+[PV](?:\s*,\s*[PV])?)?\s*$")
USED_ONLY = re.compile(r"(?:^|\s)(?P<used>[PV](?:\s*,\s*[PV])?)$")
INLINE_ENUM = re.compile(r'enum(?:eration)?\s*"(HMIGO_[A-Z0-9_]+)"')
HMIGO_EXAMPLE = re.compile(r"'\s*HMIGO_?(\d+)")


def editor_of(page: int) -> str:
    result = ""
    for first, name in EDITORS:
        if page >= first:
            result = name
    return result


def clean_lines(text: str) -> list[str]:
    """Base cleaning plus the wraps typical of enumeration names: "T" + "AG_BINARY_TAG", "...IEE" + "E_754", "...754" + "(8)"."""
    lines: list[str] = []
    for line in base.clean_lines(text):
        if lines and re.search(r"(?:Enum|enum\s*\")\s*HMIGO_[A-Z0-9_]*$", lines[-1]) and re.match(r"^[A-Z0-9_]+(?:\b|$)", line):
            lines[-1] += line
        elif lines and re.search(r"\(HMIGO_[A-Z0-9_]*$", lines[-1]):
            lines[-1] += line
            if len(lines) > 1 and re.fullmatch(r"\w+", lines[-2]) and lines[-1].startswith("("):
                lines[-2:] = [lines[-2] + " " + lines[-1]]
        elif lines and re.fullmatch(r"[•\s]*[A-Z][A-Z0-9_]{5,}", lines[-1]) and re.fullmatch(r"[A-Z0-9_]+\s*\((?:\d+|&H[0-9A-Fa-f]+)\)", line):
            lines[-1] += line
        elif lines and re.fullmatch(r"[A-Z]", lines[-1]) and re.match(r"^[A-Z][A-Z0-9]*_", line):
            lines[-1] += line
        elif lines and re.fullmatch(r"[A-Z]_\d+", line) and re.match(r"^[•\s]*[A-Z][A-Z0-9_]*$", lines[-1]):
            lines[-1] += line
        elif lines and re.fullmatch(r"\(\d+\)", line) and re.match(r"^[•\s]*[A-Z][A-Z0-9_]{3,}$", lines[-1]):
            lines[-1] += " " + line
        else:
            lines.append(line)
    return lines


def parse_function_blocks(lines: list[tuple[int, str]]) -> list[dict]:
    blocks = []
    index = 0
    while index < len(lines):
        match = FUNCTION_HEADING.match(lines[index][1])
        following = lines[index + 1][1].lower() if index + 1 < len(lines) else ""
        if not match or "页" in lines[index][1] or following != "description":
            index += 1
            continue
        block = {"name": match.group("name"), "page": lines[index][0], "body": [], "syntax": [], "params": [], "see": []}
        mode = "intro"
        index += 1
        while index < len(lines):
            line = lines[index][1]
            nxt = lines[index + 1][1].lower() if index + 1 < len(lines) else ""
            if FUNCTION_HEADING.match(line) and nxt == "description" and "页" not in line:
                break
            index += 1
            lowered = line.lower()
            label = base.LABEL_MODES.get(lowered) or ("see" if line == base.SEE_ALSO else None)
            if label:
                mode = label
            elif mode == "syntax":
                if line.startswith(("Expression", "Expr", "Required", "Necessary")) and block["syntax"] and \
                        block["syntax"][-1].count("(") <= block["syntax"][-1].count(")"):
                    mode = "after-syntax"
                else:
                    block["syntax"].append(line)
            elif mode == "parameters":
                block["params"].append(line)
            elif mode == "see":
                block["see"].append(line)
            else:
                block["body"].append(line)
        blocks.append(block)
    return blocks


def parse_parameters(lines: list[str]) -> tuple[list[tuple[str, str]], dict[str, list[tuple[str, str]]]]:
    """Parameter rows as (name, type) and, per enumeration type, the (value, number) pairs listed under the row."""
    params: list[tuple[str, str]] = []
    enums: dict[str, list[tuple[str, str]]] = {}
    current = ""
    for line in lines:
        row = PARAM_ROW.match(line)
        if row and not line.startswith("Parameter"):
            params.append((row.group("name"), row.group("type")))
            current = row.group("type") if ENUM_TYPE.match(row.group("type")) else ""
            continue
        value = ENUM_VALUE.match(line)
        if current and value and re.fullmatch(r"[A-Z][A-Z0-9_]+", value.group("value")):
            enums.setdefault(current, []).append((value.group("value"), value.group("number") or ""))
    return params, enums


def describe_function(block: dict) -> dict:
    params, enums = parse_parameters(block["params"])
    body = " ".join(block["body"])
    return {
        "name": block["name"],
        "editor": editor_of(block["page"]),
        "page": block["page"],
        "syntax": base.pick_syntax(block["syntax"]),
        "parameters": "; ".join(f"{n} ({t})" for n, t in params),
        "enums": ",".join(enums),
        "examples": ",".join(f"HMIGO_{n}" for n in dict.fromkeys(HMIGO_EXAMPLE.findall(body + " " + " ".join(block["params"])))),
        "summary": base.first_sentence(block["body"]),
        "_enum_values": enums,
    }


def parse_property_rows(lines: list[tuple[int, str]]) -> list[dict]:
    """Rows of the "Object property / Description / Read/Write" tables.

    A row ends with Yes/no or Yes/yes. The trigger table of Tag Logging has no Read/Write value, only the
    "is used in" letters P and V; its rows end with those.
    """
    rows = []
    in_table = used_table = False
    pending: list[tuple[int, str]] = []
    for page, line in lines:
        if line.startswith(TABLE_HEADER):
            in_table, used_table, pending = True, False, []
            continue
        if not in_table:
            continue
        if line.lower() in HEADER_TAIL:
            used_table = used_table or line.lower() == "is used in"
            continue
        if line.startswith(("You will find", "说明", base.SEE_ALSO)) or FUNCTION_HEADING.match(line):
            in_table, pending = False, []
            continue
        pending.append((page, line))
        if ROW_END.search(line) or (used_table and not line.startswith("•") and USED_ONLY.search(line)):
            row = property_from_lines(pending, used_table)
            if row:
                rows.append(row)
            pending = []
    return rows


def property_from_lines(raw: list[tuple[int, str]], used_table: bool = False) -> dict | None:
    texts = [text for _, text in raw]
    # Drop the tail of a previous row that ran past its terminator, for example "(onl y for external tag)".
    while texts and not re.match(r"^[A-Z][A-Za-z0-9]*(?:\s|$)", texts[0]) and len(texts) > 1:
        texts.pop(0)
        raw = raw[1:]
    name_parts, index = [], 0
    while index < len(texts) and " " not in texts[index] and not texts[index].startswith("("):
        name_parts.append(texts[index])
        index += 1
    if not name_parts:
        first = texts[0].split(" ", 1)
        name_parts, texts[0] = [first[0]], first[1] if len(first) > 1 else ""
        index = 0
    name = "".join(name_parts)
    if not re.fullmatch(r"[A-Z][A-Za-z0-9]{2,40}", name):
        return None
    rest = texts[index:]
    enum_type = ""
    if rest and rest[0].startswith("("):
        parts = []
        while rest and not parts or (rest and ")" not in "".join(parts)):
            parts.append(rest.pop(0))
        enum_type = "".join(parts).strip("()")
        enum_type = re.sub(r"\s+", "", enum_type)
    description = " ".join(rest)
    access_match = ROW_END.search(description)
    access = "read" if access_match and "/no" in access_match.group(0).lower() else "read/write"
    used_in = re.sub(r"\s+", "", access_match.group("used") or "") if access_match else ""
    description = ROW_END.sub("", description).strip()
    if access_match is None and used_table:
        used_only = USED_ONLY.search(description)
        access = ""  # the table prints no Read/Write value for these rows
        if used_only:
            used_in = re.sub(r"\s+", "", used_only.group("used"))
            description = description[: used_only.start()].strip()
    inline = INLINE_ENUM.search(description)
    enum_type = enum_type if ENUM_TYPE.match(enum_type) else (inline.group(1) if inline else "")
    return {"property": name, "enum": enum_type, "access": access, "used_in": used_in,
            "page": raw[0][0], "description": base.first_sentence([description]), "_lines": rest}


def parse_enum_values(lines: list[tuple[int, str]]) -> list[tuple[str, str, str, int]]:
    """"NAME (n)" bullets, assigned to the enumeration named just before them.

    The current enumeration is dropped at a table row end, a parameter row, a label line, or after more than three
    lines that are not value lines, so that a later list is not attributed to an earlier enumeration.
    """
    values = []
    current, gap = "", 0
    previous = ""
    for page, line in lines:
        compact = re.sub(r"\s+", "", line)
        # The enumeration name can sit on the line after "...of the enum".
        joined = previous[-12:] + compact
        previous = compact
        enum_here = re.search(r"\((HMIGO_[A-Z0-9_]+)\)", compact)
        quoted = re.search(r'(?:enum(?:eration)?"|Enum)(HMIGO_[A-Z0-9_]+)', joined)
        if enum_here or quoted:
            current, gap = (enum_here or quoted).group(1), 0
        match = ENUM_VALUE.match(line)
        is_value = bool(current and match and line.lstrip().startswith(("•", match.group("value"))))
        if is_value:
            values.append((current, match.group("value"), match.group("number") or "", page))
            gap = 0
            continue
        boundary = ROW_END.search(line) or PARAM_ROW.match(line) or line.lower() in base.LABEL_MODES or line == base.SEE_ALSO \
            or FUNCTION_HEADING.match(line) or line.startswith(TABLE_HEADER)
        gap += 1
        if boundary and not (enum_here or quoted) or gap > 6:
            current = ""
    return values


def tidy_enums(values: list[tuple[str, str, str, int]], known: set[str]) -> list[tuple[str, str, str, int]]:
    """Drop what the page layout makes unreliable.

    - Enumerations whose name is not a complete name seen elsewhere (a cut "HMIGO_TL").
    - A value listed under several enumerations stays with the one whose name best matches its prefix.
    - Un-numbered values of an enumeration that also has numbered ones are repeats or cut fragments.
    """
    values = [row for row in values if row[0] in known]
    owners: dict[str, str] = {}
    for enum, value, _, _ in values:
        stem = enum.removeprefix("HMIGO_")
        score = len(os.path.commonprefix([stem, value]))
        if value not in owners or score > owners[value][1]:
            owners[value] = (enum, score)
    values = [row for row in values if owners[row[1]][0] == row[0]]
    numbered = {enum for enum, _, number, _ in values if number}
    return [row for row in values if row[2] or row[0] not in numbered]


def complete_enum_names(values: list[tuple[str, str, str, int]], known: set[str]) -> list[tuple[str, str, str, int]]:
    """An enumeration name cut by a line break ("HMIGO_SINGLE_AL") is completed from the names seen in full."""
    names = known | {enum for enum, _, _, _ in values}
    fixed = []
    for enum, value, number, page in values:
        longer = [name for name in names if name != enum and name.startswith(enum)]
        if enum not in known and len(longer) == 1:
            enum = longer[0]
        fixed.append((enum, value, number, page))
    return fixed


def merge_enums(values: list[tuple[str, str, str, int]]) -> list[tuple[str, str, str, int]]:
    """One row per (enumeration, value); a printed number wins over a repeat without one."""
    merged: dict[tuple[str, str], tuple[str, str, str, int]] = {}
    for enum, value, number, page in values:
        key = (enum, value)
        if key not in merged:
            merged[key] = (enum, value, number, page)
        elif number and not merged[key][2]:
            merged[key] = (enum, value, number, page)
    return list(merged.values())


def extract(reader: PdfReader) -> tuple[list[dict], list[dict], list[tuple[str, str, str, int]]]:
    lines: list[tuple[int, str]] = []
    for page in range(FIRST_PAGE, LAST_PAGE + 1):
        lines.extend((page, line) for line in clean_lines(reader.pages[page - 1].extract_text() or ""))
    functions = [describe_function(block) for block in parse_function_blocks(lines)]
    properties = parse_property_rows(lines)
    for row in properties:
        row["editor"] = editor_of(row["page"])
    known = {t for f in functions for t in f["enums"].split(",") if t} | {p["enum"] for p in properties if p["enum"]}
    known |= {t.split("(")[-1].strip(")") for f in functions for t in f["parameters"].split("; ") if "(HMIGO_" in t}
    known.add("HMIGO_OBJECT_STATE")
    tokens = set(re.findall(r"HMIGO_[A-Z0-9_]+", " ".join(re.sub(r"\s+", "", line) for _, line in lines)))
    known |= {t for t in tokens if not any(other != t and other.startswith(t) for other in tokens)}
    enums = merge_enums(complete_enum_names(parse_enum_values(lines), known))
    index = {(e, v): i for i, (e, v, _, _) in enumerate(enums)}
    for function in functions:
        for enum, values in function["_enum_values"].items():
            for value, number in values:
                position = index.get((enum, value))
                if position is None:
                    index[(enum, value)] = len(enums)
                    enums.append((enum, value, number, function["page"]))
                elif number and not enums[position][2]:
                    enums[position] = (enum, value, number, enums[position][3])
    return functions, properties, tidy_enums(enums, known)


def write_tables(reader: PdfReader, out_dir: Path) -> tuple[int, int, int]:
    functions, properties, enums = extract(reader)
    out_dir.mkdir(parents=True, exist_ok=True)
    fcols = ("name", "editor", "page", "syntax", "parameters", "enums", "examples", "summary")
    (out_dir / "vba-editor-functions.tsv").write_text(
        "\n".join(["\t".join(fcols)] + ["\t".join(str(f[c]) for c in fcols) for f in functions]) + "\n", encoding="utf-8", newline="\n")
    pcols = ("editor", "property", "enum", "access", "used_in", "page", "description")
    (out_dir / "vba-editor-properties.tsv").write_text(
        "\n".join(["\t".join(pcols)] + ["\t".join(str(p[c]) for c in pcols) for p in properties]) + "\n", encoding="utf-8", newline="\n")
    (out_dir / "vba-editor-enums.tsv").write_text(
        "\n".join(["enum\tvalue\tnumber\tpage"] + [f"{e}\t{v}\t{n}\t{p}" for e, v, n, p in enums]) + "\n", encoding="utf-8", newline="\n")
    return len(functions), len(properties), len(enums)


def main(argv: list[str] | None = None) -> int:
    root = Path(__file__).resolve().parents[1]
    parser = argparse.ArgumentParser(description=__doc__)
    parser.add_argument("--pdf", type=Path, default=root / "manuals" / MANUAL_NAME)
    parser.add_argument("--out-dir", type=Path, default=root / "references")
    args = parser.parse_args(argv)
    try:
        counts = write_tables(PdfReader(args.pdf.resolve(strict=True)), args.out_dir)
    except (OSError, ValueError) as error:
        print(f"Editor table build failed: {error}", file=sys.stderr)
        return 2
    print("vba-editor tables: {} functions, {} properties, {} enum values".format(*counts))
    return 0


if __name__ == "__main__":
    sys.stdout.reconfigure(encoding="utf-8")
    sys.stderr.reconfigure(encoding="utf-8")
    raise SystemExit(main())
