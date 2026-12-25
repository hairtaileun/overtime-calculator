"""Static OOXML integrity & formula consistency audit for 2027초과v3.4(개발중).xlsm."""
import hashlib
import sys
import zipfile
import xml.etree.ElementTree as ET
from pathlib import Path

NS = {
    "m": "http://schemas.openxmlformats.org/spreadsheetml/2006/main",
    "r": "http://schemas.openxmlformats.org/officeDocument/2006/relationships",
}

EXPECTED_SHEETS = ["설정", "급량"] + [f"{m}월" for m in range(1, 13)]


def need(cond: bool, label: str) -> None:
    if not cond:
        raise AssertionError(f"V34_AUDIT_FAIL {label}")


def main() -> None:
    path = Path(sys.argv[1]) if len(sys.argv) > 1 else Path("2027초과v3.4(개발중).xlsm")
    need(path.is_file(), "binary-exists")
    raw = path.read_bytes()
    file_sha = hashlib.sha256(raw).hexdigest()

    with zipfile.ZipFile(path, "r") as z:
        need(z.testzip() is None, "zip-integrity")
        names = set(z.namelist())
        need("xl/vbaProject.bin" in names, "vba-present")
        vba_sha = hashlib.sha256(z.read("xl/vbaProject.bin")).hexdigest()
        need(not any(n.startswith("xl/externalLinks/") for n in names), "no-external-links")

        # Shared strings
        sst = []
        if "xl/sharedStrings.xml" in names:
            sst_root = ET.fromstring(z.read("xl/sharedStrings.xml"))
            for si in sst_root.findall("m:si", NS):
                sst.append("".join(t.text or "" for t in si.findall(".//m:t", NS)))

        wb_root = ET.fromstring(z.read("xl/workbook.xml"))
        rels_root = ET.fromstring(z.read("xl/_rels/workbook.xml.rels"))
        rel_map = {rel.attrib["Id"]: rel.attrib["Target"].lstrip("/") for rel in rels_root}

        sheets = []
        sheet_paths = {}
        for sh in wb_root.findall(".//m:sheets/m:sheet", NS):
            name = sh.attrib["name"]
            rid = sh.attrib[f"{{{NS['r']}}}id"]
            target = rel_map[rid]
            if not target.startswith("xl/"):
                target = "xl/" + target
            sheets.append(name)
            sheet_paths[name] = target
        need(sheets == EXPECTED_SHEETS, f"14-sheets got={sheets}")

        # No legacy _FilterDatabase
        for dn in wb_root.findall(".//m:definedNames/m:definedName", NS):
            need(dn.attrib.get("name") != "_xlnm._FilterDatabase", "no-legacy-filter-name")

        # Inspect every sheet for cached errors, broken refs, freeze panes
        def cell_val(c):
            t = c.attrib.get("t")
            v = c.find("m:v", NS)
            if v is None:
                inline = c.find("m:is", NS)
                if inline is not None:
                    return "".join(x.text or "" for x in inline.findall(".//m:t", NS))
                return None
            if t == "s":
                return sst[int(v.text)]
            return v.text

        for name in EXPECTED_SHEETS:
            root = ET.fromstring(z.read(sheet_paths[name]))
            need(root.find(".//m:sheetViews/m:sheetView/m:pane", NS) is None, f"no-freeze-{name}")
            for c in root.findall(".//m:sheetData/m:row/m:c", NS):
                ref = c.attrib.get("r", "")
                f_el = c.find("m:f", NS)
                if f_el is not None and f_el.text:
                    need("#REF!" not in f_el.text, f"no-broken-ref-{name}-{ref}")
                if c.attrib.get("t") == "e":
                    raise AssertionError(f"cached-error-{name}-{ref}")

        # Inspect monthly sheets for v3.4 improvements (#1 & #2)
        for m in range(1, 13):
            name = f"{m}월"
            last = 30 if m == 2 else (31 if m in (4, 6, 9, 11) else 32)
            root = ET.fromstring(z.read(sheet_paths[name]))
            cells = {c.attrib["r"]: c for c in root.findall(".//m:sheetData/m:row/m:c", NS)}

            need(cell_val(cells["E1"]) == "추가제외", f"{name}-E1-header")

            # E2:E{last} must be completely blank (no formula, no value)
            for r in range(2, last + 1):
                ec = cells.get(f"E{r}")
                if ec is not None:
                    need(ec.find("m:f", NS) is None, f"{name}-E{r}-no-formula")
                    need(cell_val(ec) is None, f"{name}-E{r}-blank")

            # F2, G2, H2 formulas must exist and reflect v3.4 auto 1h deduction + blank E handling
            f2 = cells["F2"].find("m:f", NS).text
            g2 = cells["G2"].find("m:f", NS).text
            h2 = cells["H2"].find("m:f", NS).text
            need("-600" in f2 and "-60-" in f2 and 'IF(INDEX($E:$E,ROW())="",0,' in f2, f"{name}-F2-v34-formula")
            need('IF(INDEX($E:$E,ROW())="",0,' in g2, f"{name}-G2-v34-formula")
            need("TIME(19,0,0)" in h2, f"{name}-H2-v34-formula")

            # Verify every row 2..last in F, G, H matches row 2 formula (shared or explicit)
            for col, expected_f in (("F", f2), ("G", g2), ("H", h2)):
                for r in range(2, last + 1):
                    c = cells.get(f"{col}{r}")
                    need(c is not None, f"{name}-{col}{r}-exists")
                    f_el = c.find("m:f", NS)
                    need(f_el is not None, f"{name}-{col}{r}-has-formula")
                    if f_el.text:
                        need(f_el.text == expected_f, f"{name}-{col}{r}-formula-parity")

            # Verify shorthand-capable Data Validations on C, D, E
            dvs = root.findall(".//m:dataValidations/m:dataValidation", NS)
            dv_by_sqref = {dv.attrib.get("sqref", ""): dv for dv in dvs}
            active_last = 29 if m == 2 else last
            for col in ("C", "D", "E"):
                sq = f"{col}2:{col}{active_last}"
                need(sq in dv_by_sqref, f"{name}-dv-{sq}")
                f1 = dv_by_sqref[sq].find("m:formula1", NS).text
                need("2359" in f1 and "0.0000001" in f1, f"{name}-dv-shorthand-{sq}")
                if col == "E":
                    need(dv_by_sqref[sq].attrib.get("allowBlank") == "1", f"{name}-dv-E-allowBlank")

            # Verify duty formula accepts blank E
            duty_f = cells[f"F{last+4}"].find("m:f", NS).text
            need(f'(V33M{m}E="")' in duty_f, f"{name}-duty-blank-E")

    print(f"V34_AUDIT_PASS sha256={file_sha} size={len(raw)} vba_sha256={vba_sha}")


if __name__ == "__main__":
    main()
