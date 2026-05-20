import argparse
import os
import re
import shutil
import tempfile
import zipfile
from xml.etree import ElementTree as ET


MAIN_NS = "http://schemas.openxmlformats.org/spreadsheetml/2006/main"
REL_NS = "http://schemas.openxmlformats.org/package/2006/relationships"
OFFICE_REL_NS = "http://schemas.openxmlformats.org/officeDocument/2006/relationships"
NS = {
    "main": MAIN_NS,
    "rel": REL_NS,
    "office_rel": OFFICE_REL_NS,
}

ET.register_namespace("", MAIN_NS)
ET.register_namespace("r", OFFICE_REL_NS)


def qname(ns, name):
    return f"{{{ns}}}{name}"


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


def iter_refs(range_ref):
    start, end = range_ref.split(":")
    c1, r1 = split_cell(start)
    c2, r2 = split_cell(end)
    for row in range(r1, r2 + 1):
        for col in range(c1, c2 + 1):
            yield f"{num_to_col(col)}{row}"


def sheet_map(root, rels_root):
    rel_map = {r.attrib["Id"]: r.attrib["Target"] for r in rels_root}
    sheets = {}
    for sheet in root.findall("main:sheets/main:sheet", NS):
        rid = sheet.attrib[qname(OFFICE_REL_NS, "id")]
        sheets[sheet.attrib["name"]] = "xl/" + rel_map[rid]
    return sheets


def ensure_row(sheet_root, row_num):
    sheet_data = sheet_root.find("main:sheetData", NS)
    rows = sheet_data.findall("main:row", NS)
    for row in rows:
        if int(row.attrib["r"]) == row_num:
            return row
    row = ET.Element(qname(MAIN_NS, "row"), {"r": str(row_num)})
    inserted = False
    for idx, existing in enumerate(rows):
        if int(existing.attrib["r"]) > row_num:
            sheet_data.insert(idx, row)
            inserted = True
            break
    if not inserted:
        sheet_data.append(row)
    return row


def ensure_cell(sheet_root, ref):
    col_num, row_num = split_cell(ref)
    row = ensure_row(sheet_root, row_num)
    cells = row.findall("main:c", NS)
    for cell in cells:
        if cell.attrib.get("r") == ref:
            return cell
    cell = ET.Element(qname(MAIN_NS, "c"), {"r": ref})
    inserted = False
    for idx, existing in enumerate(cells):
        existing_col, _ = split_cell(existing.attrib["r"])
        if existing_col > col_num:
            row.insert(idx, cell)
            inserted = True
            break
    if not inserted:
        row.append(cell)
    return cell


def clear_cell_formula_value(cell):
    for child in list(cell):
        if child.tag in {
            qname(MAIN_NS, "f"),
            qname(MAIN_NS, "v"),
            qname(MAIN_NS, "is"),
        }:
            cell.remove(child)
    for attr in ("t", "cm", "vm"):
        cell.attrib.pop(attr, None)


def set_formula(sheet_root, ref, formula):
    cell = ensure_cell(sheet_root, ref)
    clear_cell_formula_value(cell)
    formula_el = ET.Element(qname(MAIN_NS, "f"))
    formula_el.text = formula
    cell.insert(0, formula_el)


def clear_range(sheet_root, range_ref, keep=()):
    keep = set(keep)
    for ref in iter_refs(range_ref):
        if ref in keep:
            continue
        cell = ensure_cell(sheet_root, ref)
        clear_cell_formula_value(cell)


def unique_count_formula(cell_range, singular, plural_suffix="s", stem=None):
    label_stem = stem if stem is not None else singular
    return (
        f'_xlfn.LET(_xlpm.n,IFERROR(ROWS(_xlfn.UNIQUE(_xlfn._xlws.FILTER({cell_range},{cell_range}<>""))),0),'
        f'_xlpm.n&" {label_stem}"&IF(_xlpm.n=1,"","{plural_suffix}"))'
    )


def byrow_sumifs(sum_range, criteria):
    parts = [sum_range]
    for rng, idx in criteria:
        parts.append(rng)
        parts.append(f"INDEX(_xlpm.r,1,{idx})")
    return f"_xlfn.BYROW(_xlpm.keys,_xlfn.LAMBDA(_xlpm.r,SUMIFS({','.join(parts)})))"


def grouped_formula(key_defs, sum_defs, mask, header, order_by=None, source_rows="5:502"):
    key_names = ",".join(name for name, _ in key_defs)
    key_ranges = ",".join(rng for _, rng in key_defs)
    sum_names = ",".join(name for name, _ in sum_defs)
    sum_ranges = ",".join(rng for _, rng in sum_defs)
    definitions = []
    definitions.extend(f"_xlpm.{name},{rng}" for name, rng in key_defs)
    definitions.extend(f"_xlpm.{name},{rng}" for name, rng in sum_defs)
    definitions.append(f"_xlpm.mask,{mask}")
    prefixed_key_names = ",".join(f"_xlpm.{name}" for name, _ in key_defs)
    definitions.append(f"_xlpm.keys,_xlfn.UNIQUE(_xlfn._xlws.FILTER(_xlfn.HSTACK({prefixed_key_names}),_xlpm.mask))")
    sum_cols = []
    for sum_name, _ in sum_defs:
        criteria = [(f"_xlpm.{name}", idx + 1) for idx, (name, _) in enumerate(key_defs)]
        sum_cols.append(byrow_sumifs(f"_xlpm.{sum_name}", criteria))
    data = f"_xlfn.HSTACK(_xlpm.keys,{','.join(sum_cols)})"
    if order_by:
        sort_args = []
        for col_idx, direction in order_by:
            sort_args.append(f"_xlfn.CHOOSECOLS(_xlpm.data,{col_idx})")
            sort_args.append(str(direction))
        data_expr = f"_xlfn.SORTBY(_xlpm.data,{','.join(sort_args)})"
    else:
        data_expr = "_xlpm.data"
    return (
        "IFERROR(_xlfn.LET("
        + ",".join(definitions)
        + f',_xlpm.data,{data},_xlfn.VSTACK({header},{data_expr})),"")'
    )


def convert_reports(sheet_root):
    for ref, formula in {
        "A4": unique_count_formula("A$6:A502", "Resource"),
        "D4": unique_count_formula("D$6:D502", "Overhead"),
        "F4": unique_count_formula("F$6:F502", "Team"),
        "K4": unique_count_formula("K$6:K502", "Release"),
        "O4": unique_count_formula("O$6:O502", "Component"),
        "P4": unique_count_formula("P$6:P502", "Release"),
        "Q4": unique_count_formula("Q$6:Q502", "Priority", "ies", "Priorit"),
        "T4": unique_count_formula("T$6:T502", "Component"),
        "U4": unique_count_formula("U$6:U502", "Release"),
        "V4": unique_count_formula("V$6:V502", "Phase"),
        "Y4": unique_count_formula("Y$6:Y502", "Component"),
        "Z4": unique_count_formula("Z$6:Z502", "Release"),
        "AA4": unique_count_formula("AA$6:AA502", "Epic"),
        "AD4": unique_count_formula("AD$6:AD502", "Component"),
        "AE4": unique_count_formula("AE$6:AE502", "Release"),
        "AF4": unique_count_formula("AF$6:AF502", "Epic"),
        "AG4": unique_count_formula("AG$6:AG502", "Story", "ies", "Stor"),
        "AH4": unique_count_formula("AH$6:AH502", "Level"),
        "AL4": unique_count_formula("AL$6:AL502", "Component"),
        "AM4": unique_count_formula("AM$6:AM502", "Release"),
        "AN4": unique_count_formula("AN$6:AN502", "Phase"),
        "AO4": unique_count_formula("AO$6:AO502", "Epic"),
        "AP4": unique_count_formula("AP$6:AP502", "Level"),
    }.items():
        set_formula(sheet_root, ref, formula)

    set_formula(
        sheet_root,
        "A5",
        (
            "IFERROR(_xlfn.LET(_xlpm.k,Contingencies!$K$5:$K$502,_xlpm.t,Contingencies!$T$5:$T$502,"
            '_xlpm.u,Contingencies!$U$5:$U$502,_xlpm.keys,_xlfn.UNIQUE(_xlfn._xlws.FILTER(_xlpm.k,_xlpm.t<>0)),'
            '_xlfn.VSTACK({"","sum ","sum "},_xlfn.HSTACK(_xlpm.keys,SUMIF(_xlpm.k,_xlpm.keys,_xlpm.t),SUMIF(_xlpm.k,_xlpm.keys,_xlpm.u)))),"")'
        ),
    )
    clear_range(sheet_root, "A5:C502", keep={"A5"})

    set_formula(
        sheet_root,
        "K5",
        grouped_formula(
            [("a", "Contingencies!$A$5:$A$502"), ("l", "Contingencies!$L$5:$L$502")],
            [("aj", "Contingencies!$AJ$5:$AJ$502"), ("ak", "Contingencies!$AK$5:$AK$502")],
            '((Contingencies!$G$5:$G$502<>"")+(Contingencies!$AJ$5:$AJ$502<>0))>0',
            '{"","","sum ","sum "}',
        ),
    )
    clear_range(sheet_root, "K5:N502", keep={"K5"})

    set_formula(
        sheet_root,
        "O5",
        grouped_formula(
            [
                ("a", "Contingencies!$A$5:$A$502"),
                ("b", "Contingencies!$B$5:$B$502"),
                ("j", "Contingencies!$J$5:$J$502"),
            ],
            [("aj", "Contingencies!$AJ$5:$AJ$502"), ("ak", "Contingencies!$AK$5:$AK$502")],
            '((Contingencies!$G$5:$G$502<>"")+(Contingencies!$AJ$5:$AJ$502<>0))>0',
            '{"","","","sum ","sum "}',
        ),
    )
    clear_range(sheet_root, "O5:S502", keep={"O5"})

    set_formula(
        sheet_root,
        "T5",
        grouped_formula(
            [
                ("a", "Contingencies!$A$5:$A$502"),
                ("b", "Contingencies!$B$5:$B$502"),
                ("c", "Contingencies!$C$5:$C$502"),
            ],
            [("aj", "Contingencies!$AJ$5:$AJ$502"), ("ak", "Contingencies!$AK$5:$AK$502")],
            '((Contingencies!$G$5:$G$502<>"")+(Contingencies!$AJ$5:$AJ$502<>0))>0',
            '{"","","","sum ","sum "}',
            order_by=[(2, 1), (3, -1)],
        ),
    )
    clear_range(sheet_root, "T5:X502", keep={"T5"})

    set_formula(
        sheet_root,
        "Y5",
        grouped_formula(
            [
                ("a", "Contingencies!$A$5:$A$502"),
                ("b", "Contingencies!$B$5:$B$502"),
                ("e", "Contingencies!$E$5:$E$502"),
            ],
            [("aj", "Contingencies!$AJ$5:$AJ$502"), ("ak", "Contingencies!$AK$5:$AK$502")],
            '((Contingencies!$G$5:$G$502<>"")+(Contingencies!$AJ$5:$AJ$502<>0))>0',
            '{"","","","sum ","sum "}',
            order_by=[(2, 1), (3, 1)],
        ),
    )
    clear_range(sheet_root, "Y5:AC502", keep={"Y5"})

    set_formula(
        sheet_root,
        "AD5",
        grouped_formula(
            [
                ("a", "Contingencies!$A$5:$A$502"),
                ("b", "Contingencies!$B$5:$B$502"),
                ("e", "Contingencies!$E$5:$E$502"),
                ("f", "Contingencies!$F$5:$F$502"),
                ("d", "Contingencies!$D$5:$D$502"),
                ("i", "Contingencies!$I$5:$I$502"),
            ],
            [("aj", "Contingencies!$AJ$5:$AJ$502"), ("ak", "Contingencies!$AK$5:$AK$502")],
            '((Contingencies!$G$5:$G$502<>"")+(Contingencies!$AJ$5:$AJ$502<>0))>0',
            '{"","","","","","","sum ","sum "}',
            order_by=[(2, 1), (3, 1), (4, 1)],
        ),
    )
    clear_range(sheet_root, "AD5:AK502", keep={"AD5"})

    set_formula(
        sheet_root,
        "AL5",
        grouped_formula(
            [
                ("a", "Contingencies!$A$5:$A$502"),
                ("b", "Contingencies!$B$5:$B$502"),
                ("c", "Contingencies!$C$5:$C$502"),
                ("e", "Contingencies!$E$5:$E$502"),
                ("d", "Contingencies!$D$5:$D$502"),
            ],
            [("aj", "Contingencies!$AJ$5:$AJ$502"), ("ak", "Contingencies!$AK$5:$AK$502")],
            '(((Contingencies!$G$5:$G$502<>"")+(Contingencies!$AJ$5:$AJ$502<>0))>0)*(Contingencies!$C$5:$C$502="Deliver")',
            '{"","","","","","sum ","sum "}',
            order_by=[(2, 1), (4, 1)],
        ),
    )
    clear_range(sheet_root, "AL5:AR502", keep={"AL5"})

    for row, role in {6: "CAPS", 7: "DESIGN", 8: "DEV", 9: "PRODUCT", 10: "QA"}.items():
        set_formula(sheet_root, f"G{row}", f'SUMIFS(Contingencies!$T$5:$T$502,Contingencies!$L$5:$L$502,"{role}")')
        set_formula(sheet_root, f"H{row}", f'SUMIFS(Contingencies!$U$5:$U$502,Contingencies!$L$5:$L$502,"{role}")')

    set_formula(
        sheet_root,
        "F11",
        (
            "IFERROR(_xlfn.LET(_xlpm.l,Contingencies!$L$5:$L$502,_xlpm.t,Contingencies!$T$5:$T$502,"
            "_xlpm.u,Contingencies!$U$5:$U$502,"
            '_xlpm.mask,(_xlpm.l<>"")*(_xlpm.l<>"CAPS")*(_xlpm.l<>"DESIGN")*(_xlpm.l<>"DEV")*(_xlpm.l<>"PRODUCT")*(_xlpm.l<>"QA"),'
            '_xlpm.keys,_xlfn.UNIQUE(_xlfn._xlws.FILTER(_xlpm.l,_xlpm.mask)),_xlfn.HSTACK(_xlpm.keys,SUMIF(_xlpm.l,_xlpm.keys,_xlpm.t),SUMIF(_xlpm.l,_xlpm.keys,_xlpm.u))),"")'
        ),
    )
    clear_range(sheet_root, "F11:H502", keep={"F11"})


def convert_jira_importer(sheet_root):
    set_formula(
        sheet_root,
        "A16",
        (
            "IFERROR(_xlfn._xlws.FILTER(_xlfn.HSTACK(Contingencies!$A$5:$A$2511,Contingencies!$B$5:$B$2511,"
            "Contingencies!$E$5:$E$2511,Contingencies!$F$5:$F$2511,Contingencies!$G$5:$G$2511,"
            "Contingencies!$H$5:$H$2511,Contingencies!$T$5:$T$2511,Contingencies!$K$5:$K$2511),"
            '((Contingencies!$G$5:$G$2511<>"")+(Contingencies!$T$5:$T$2511<>0))>0),"")'
        ),
    )
    clear_range(sheet_root, "A16:H2511", keep={"A16"})


def enable_full_calc(workbook_root):
    calc = workbook_root.find("main:calcPr", NS)
    if calc is None:
        calc = ET.SubElement(workbook_root, qname(MAIN_NS, "calcPr"))
    calc.attrib["calcMode"] = "auto"
    calc.attrib["fullCalcOnLoad"] = "1"
    calc.attrib["forceFullCalc"] = "1"


def convert(input_path, output_path):
    with tempfile.TemporaryDirectory() as tmp:
        with zipfile.ZipFile(input_path) as zin:
            zin.extractall(tmp)

        wb_path = os.path.join(tmp, "xl", "workbook.xml")
        rels_path = os.path.join(tmp, "xl", "_rels", "workbook.xml.rels")
        workbook_root = ET.parse(wb_path).getroot()
        rels_root = ET.parse(rels_path).getroot()
        sheets = sheet_map(workbook_root, rels_root)

        reports_path = os.path.join(tmp, sheets["Reports"].replace("/", os.sep))
        reports_tree = ET.parse(reports_path)
        convert_reports(reports_tree.getroot())
        reports_tree.write(reports_path, encoding="utf-8", xml_declaration=True)

        jira_path = os.path.join(tmp, sheets["WIP-Jira Importer"].replace("/", os.sep))
        jira_tree = ET.parse(jira_path)
        convert_jira_importer(jira_tree.getroot())
        jira_tree.write(jira_path, encoding="utf-8", xml_declaration=True)

        enable_full_calc(workbook_root)
        ET.ElementTree(workbook_root).write(wb_path, encoding="utf-8", xml_declaration=True)

        if os.path.exists(output_path):
            os.remove(output_path)
        with zipfile.ZipFile(output_path, "w", zipfile.ZIP_DEFLATED) as zout:
            for root, _, files in os.walk(tmp):
                for file_name in files:
                    full = os.path.join(root, file_name)
                    rel = os.path.relpath(full, tmp).replace(os.sep, "/")
                    zout.write(full, rel)


def main():
    parser = argparse.ArgumentParser()
    parser.add_argument("input")
    parser.add_argument("output")
    args = parser.parse_args()
    os.makedirs(os.path.dirname(os.path.abspath(args.output)), exist_ok=True)
    convert(args.input, args.output)


if __name__ == "__main__":
    main()
