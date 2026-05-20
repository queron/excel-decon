import argparse
import json
import re
import zipfile
from xml.etree import ElementTree as ET


NS = {
    "main": "http://schemas.openxmlformats.org/spreadsheetml/2006/main",
    "rel": "http://schemas.openxmlformats.org/package/2006/relationships",
    "office_rel": "http://schemas.openxmlformats.org/officeDocument/2006/relationships",
}


def col_to_num(col):
    total = 0
    for ch in col:
        total = total * 26 + ord(ch.upper()) - 64
    return total


def num_to_col(num):
    out = ""
    while num:
        num, rem = divmod(num - 1, 26)
        out = chr(rem + 65) + out
    return out


def split_cell(ref):
    match = re.match(r"([A-Z]+)([0-9]+)", ref)
    if not match:
        raise ValueError(ref)
    return col_to_num(match.group(1)), int(match.group(2))


def parse_range(range_ref):
    start, end = range_ref.split(":")
    c1, r1 = split_cell(start)
    c2, r2 = split_cell(end)
    return c1, r1, c2, r2


def sheet_map(zf):
    workbook = ET.fromstring(zf.read("xl/workbook.xml"))
    rels = ET.fromstring(zf.read("xl/_rels/workbook.xml.rels"))
    rel_map = {r.attrib["Id"]: r.attrib["Target"] for r in rels}
    sheets = {}
    for sheet in workbook.findall("main:sheets/main:sheet", NS):
        rid = sheet.attrib[f"{{{NS['office_rel']}}}id"]
        sheets[sheet.attrib["name"]] = "xl/" + rel_map[rid]
    return sheets


def shared_strings(zf):
    if "xl/sharedStrings.xml" not in zf.namelist():
        return []
    root = ET.fromstring(zf.read("xl/sharedStrings.xml"))
    values = []
    for si in root.findall("main:si", NS):
        parts = []
        for t in si.findall(".//main:t", NS):
            parts.append(t.text or "")
        values.append("".join(parts))
    return values


def cell_text(cell, shared):
    formula = cell.find("main:f", NS)
    value = cell.find("main:v", NS)
    inline = cell.find("main:is", NS)
    if formula is not None:
        return "=" + (formula.text or "")
    if inline is not None:
        return "".join(t.text or "" for t in inline.findall(".//main:t", NS))
    if value is None:
        return ""
    raw = value.text or ""
    if cell.attrib.get("t") == "s":
        return shared[int(raw)] if raw else ""
    if cell.attrib.get("t") == "str":
        return raw
    return raw


def load_sheet(zf, path):
    return ET.fromstring(zf.read(path))


def dump_range(args):
    with zipfile.ZipFile(args.workbook) as zf:
        sheets = sheet_map(zf)
        shared = shared_strings(zf)
        root = load_sheet(zf, sheets[args.sheet])
        cells = {}
        formulas = {}
        for c in root.findall(".//main:sheetData/main:row/main:c", NS):
            ref = c.attrib.get("r")
            cells[ref] = cell_text(c, shared)
            f = c.find("main:f", NS)
            if f is not None:
                formulas[ref] = f.text or ""
        c1, r1, c2, r2 = parse_range(args.range)
        rows = []
        for row in range(r1, r2 + 1):
            values = []
            for col in range(c1, c2 + 1):
                ref = f"{num_to_col(col)}{row}"
                values.append(cells.get(ref, ""))
            rows.append(values)
        print(json.dumps(rows, indent=2))
        if args.formulas:
            hits = {ref: formula for ref, formula in formulas.items() if in_range(ref, c1, r1, c2, r2)}
            print(json.dumps(hits, indent=2))


def in_range(ref, c1, r1, c2, r2):
    col, row = split_cell(ref)
    return c1 <= col <= c2 and r1 <= row <= r2


def list_formulas(args):
    with zipfile.ZipFile(args.workbook) as zf:
        sheets = sheet_map(zf)
        for name, path in sheets.items():
            if args.sheet and name != args.sheet:
                continue
            root = load_sheet(zf, path)
            for c in root.findall(".//main:sheetData/main:row/main:c", NS):
                f = c.find("main:f", NS)
                if f is None:
                    continue
                text = f.text or ""
                if args.match and not re.search(args.match, text, re.I):
                    continue
                print(json.dumps({"sheet": name, "cell": c.attrib.get("r"), "formula": text}))


def main():
    parser = argparse.ArgumentParser()
    sub = parser.add_subparsers(dest="cmd", required=True)
    rng = sub.add_parser("range")
    rng.add_argument("workbook")
    rng.add_argument("sheet")
    rng.add_argument("range")
    rng.add_argument("--formulas", action="store_true")
    rng.set_defaults(func=dump_range)
    formulas = sub.add_parser("formulas")
    formulas.add_argument("workbook")
    formulas.add_argument("--sheet")
    formulas.add_argument("--match")
    formulas.set_defaults(func=list_formulas)
    args = parser.parse_args()
    args.func(args)


if __name__ == "__main__":
    main()
