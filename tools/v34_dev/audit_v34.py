"""Static OOXML integrity & formula consistency audit for 2027초과v3.4.xlsm."""
import hashlib
import sys
import zipfile
import xml.etree.ElementTree as ET
from pathlib import Path

NS = {
    "m": "http://schemas.openxmlformats.org/spreadsheetml/2006/main",
    "r": "http://schemas.openxmlformats.org/officeDocument/2006/relationships",
    "x14": "http://schemas.microsoft.com/office/spreadsheetml/2009/9/main",
    "xm": "http://schemas.microsoft.com/office/excel/2006/main",
}

EXPECTED_SHEETS = ["설정", "급량"] + [f"{m}월" for m in range(1, 13)]


def need(cond: bool, label: str) -> None:
    if not cond:
        raise AssertionError(f"V34_AUDIT_FAIL {label}")


def main() -> None:
    path = Path(sys.argv[1]) if len(sys.argv) > 1 else Path("2027초과v3.4.xlsm")
    need(path.is_file(), "binary-exists")
    raw = path.read_bytes()
    file_sha = hashlib.sha256(raw).hexdigest()

    with zipfile.ZipFile(path, "r") as z:
        need(z.testzip() is None, "zip-integrity")
        names = set(z.namelist())
        need("xl/vbaProject.bin" in names, "vba-present")
        vba_sha = hashlib.sha256(z.read("xl/vbaProject.bin")).hexdigest()
        need(not any(n.startswith("xl/externalLinks/") for n in names), "no-external-links")
        if "docProps/core.xml" in names:
            core_xml = z.read("docProps/core.xml").decode("utf-8", "replace")
            need("<cp:lastModifiedBy>user</cp:lastModifiedBy>" in core_xml, "sanitized-last-modified-by")
        wb_xml_raw = z.read("xl/workbook.xml").decode("utf-8", "replace")
        need("absPath" not in wb_xml_raw, "no-local-abs-path")

        sst = []
        if "xl/sharedStrings.xml" in names:
            sst_root = ET.fromstring(z.read("xl/sharedStrings.xml"))
            for si in sst_root.findall("m:si", NS):
                sst.append("".join(t.text or "" for t in si.findall(".//m:t", NS)))

        styles_root = ET.fromstring(z.read("xl/styles.xml"))
        fills = styles_root.findall("m:fills/m:fill", NS)
        fill_types = []
        for fl in fills:
            pf = fl.find("m:patternFill", NS)
            fill_types.append(pf.attrib.get("patternType", "none") if pf is not None else "none")
        xf_fill_ids = [int(xf.attrib.get("fillId", "0")) for xf in styles_root.findall("m:cellXfs/m:xf", NS)]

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

        dn_map = {}
        for dn in wb_root.findall(".//m:definedNames/m:definedName", NS):
            nm = dn.attrib.get("name", "")
            need(nm != "_xlnm._FilterDatabase", "no-legacy-filter-name")
            dn_map[nm] = dn.text or ""

        # Verify shifted V33M*J/K named ranges point to K/L
        for m in range(1, 13):
            need(f"'{m}월'!$K:$K" in dn_map.get(f"V33M{m}J", ""), f"V33M{m}J-shifted-to-K")
            need(f"'{m}월'!$L:$L" in dn_map.get(f"V33M{m}K", ""), f"V33M{m}K-shifted-to-L")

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
            pane = root.find(".//m:sheetViews/m:sheetView/m:pane", NS)
            if name == "설정":
                need(pane is None, f"no-freeze-{name}")
            else:
                need(pane is not None and pane.attrib.get("state") == "frozen" and pane.attrib.get("ySplit") == "1", f"freeze-row1-{name}")
            for c in root.findall(".//m:sheetData/m:row/m:c", NS):
                ref = c.attrib.get("r", "")
                need("cm" not in c.attrib, f"no-dynamic-array-cm-{name}-{ref}")
                f_el = c.find("m:f", NS)
                if f_el is not None and f_el.text:
                    need("#REF!" not in f_el.text, f"no-broken-ref-{name}-{ref}")
                    need("_xlfn." not in f_el.text, f"no-xlfn-{name}-{ref}")
                if c.attrib.get("t") == "e":
                    raise AssertionError(f"cached-error-{name}-{ref}")

        # Verify generalized sample vendors on 급량
        led_root = ET.fromstring(z.read(sheet_paths["급량"]))
        led_cells = {c.attrib["r"]: c for c in led_root.findall(".//m:sheetData/m:row/m:c", NS)}
        need(cell_val(led_cells.get("A2")) == "구내식당(예시)", "led-A2-generic")
        need(cell_val(led_cells.get("A3")) == "인근식당(예시)", "led-A3-generic")
        for r in range(4, 9):
            need(cell_val(led_cells.get(f"A{r}")) is None, f"led-A{r}-blank")

        # Verify 설정 B13:B18 (07:59 / 19:00 cutoffs, no B15 checkbox)
        cfg_root = ET.fromstring(z.read(sheet_paths["설정"]))
        cfg_cells = {c.attrib["r"]: c for c in cfg_root.findall(".//m:sheetData/m:row/m:c", NS)}
        need(cell_val(cfg_cells["A13"]) == "오전초과 기준시각", "cfg-A13")
        need(cell_val(cfg_cells["A14"]) == "오후초과 기준시각", "cfg-A14")
        need(abs(float(cell_val(cfg_cells["B13"])) - 479 / 1440) < 1e-7, "cfg-B13-0759")
        need(abs(float(cell_val(cfg_cells["B14"])) - 19 / 24) < 1e-7, "cfg-B14-1900")
        need(abs(float(cell_val(cfg_cells["F14"])) - 479 / 1440) < 1e-7 and abs(float(cell_val(cfg_cells["G14"])) - 479 / 1440) < 1e-7, "cfg-F14-G14-0759")
        need(abs(float(cell_val(cfg_cells["F15"])) - 19 / 24) < 1e-7 and abs(float(cell_val(cfg_cells["G15"])) - 19 / 24) < 1e-7, "cfg-F15-G15-1900")
        need(cell_val(cfg_cells["B15"]) == "정상", "cfg-B15-ok")
        need(cell_val(cfg_cells["B16"]) == "정상", "cfg-B16-ok")
        need(cell_val(cfg_cells["B17"]) == "정상", "cfg-B17-ok")
        need(cell_val(cfg_cells["B18"]) == "2027", "cfg-B18-2027")

        # Verify all 12 monthly sheets
        for m in range(1, 13):
            name = f"{m}월"
            last = 30 if m == 2 else (31 if m in (4, 6, 9, 11) else 32)
            active_last = 29 if m == 2 else last
            root = ET.fromstring(z.read(sheet_paths[name]))
            cells = {c.attrib["r"]: c for c in root.findall(".//m:sheetData/m:row/m:c", NS)}

            need(cell_val(cells["E1"]) == "추가제외", f"{name}-E1-header")
            need(cell_val(cells["I1"]) == "급량조정", f"{name}-I1-header")
            need(cell_val(cells["J1"]) == "비고", f"{name}-J1-header")
            need(cell_val(cells["K1"]) == "급량사용", f"{name}-K1-header")
            need(cell_val(cells["L1"]) == "사용금액", f"{name}-L1-header")

            for col in ("E", "I"):
                for r in range(2, last + 1):
                    ec = cells.get(f"{col}{r}")
                    if ec is not None:
                        need(ec.find("m:f", NS) is None, f"{name}-{col}{r}-no-formula")
                        need(cell_val(ec) is None, f"{name}-{col}{r}-blank")

            f2 = cells["F2"].find("m:f", NS).text
            g2 = cells["G2"].find("m:f", NS).text
            h2 = cells["H2"].find("m:f", NS).text
            need("-600" in f2 and "-60-" in f2 and "설정!$B$13" in f2 and "설정!$B$14" in f2 and "설정!$B$15" in f2, f"{name}-F2-v34")
            need("설정!$B$13" in g2 and "설정!$B$15" in g2 and "설정!$B$16" in g2 and "설정!$B$4" in g2 and "설정!$B$5" in g2 and "오전제외" in g2, f"{name}-G2-v34")
            need("설정!$B$14" in h2 and "설정!$B$15" in h2 and "설정!$B$16" in h2 and "설정!$B$5" in h2 and "설정!$B$4" in h2 and "오후제외" in h2, f"{name}-H2-v34")

            for col, expected_f in (("F", f2), ("G", g2), ("H", h2)):
                for r in range(2, last + 1):
                    c = cells.get(f"{col}{r}")
                    need(c is not None, f"{name}-{col}{r}-exists")
                    f_el = c.find("m:f", NS)
                    need(f_el is not None, f"{name}-{col}{r}-has-formula")
                    if f_el.text:
                        need(f_el.text == expected_f, f"{name}-{col}{r}-formula-parity")

            dvs = root.findall(".//m:dataValidations/m:dataValidation", NS)
            dv_by_sqref = {dv.attrib.get("sqref", ""): dv for dv in dvs}
            for col in ("C", "D", "E", "K", "L"):
                sq = f"{col}2:{col}{active_last}"
                need(sq in dv_by_sqref, f"{name}-dv-{sq}")
                f1 = dv_by_sqref[sq].find("m:formula1", NS).text
                if col in ("C", "D", "E"):
                    need("2359" in f1 and "0.0000001" in f1, f"{name}-dv-shorthand-{sq}")
            # Column I has split list DVs: weekdays -> 오전제외,오후제외,모두제외; holidays -> 모두제외
            i_dv_rows = {}
            for dv in dvs:
                f1_el = dv.find("m:formula1", NS)
                if f1_el is None or not f1_el.text:
                    continue
                f1 = f1_el.text
                for token in dv.attrib.get("sqref", "").split():
                    if token.startswith("I"):
                        need(dv.attrib.get("allowBlank") == "1", f"{name}-dv-I-allowBlank")
                        if ":" in token:
                            a_ref, b_ref = token.split(":")
                            r1, r2 = int(a_ref[1:]), int(b_ref[1:])
                        else:
                            r1 = r2 = int(token[1:])
                        for rr in range(r1, r2 + 1):
                            i_dv_rows[rr] = f1
            for rr in range(2, active_last + 1):
                need(rr in i_dv_rows, f"{name}-dv-I-row-{rr}-present")
                is_hol = cell_val(cells[f"B{rr}"]) == "휴일"
                if is_hol:
                    need("모두제외" in i_dv_rows[rr] and "오전제외" not in i_dv_rows[rr], f"{name}-dv-I-hol-{rr} got={i_dv_rows[rr]}")
                else:
                    need("오전제외,오후제외,모두제외" in i_dv_rows[rr], f"{name}-dv-I-wk-{rr} got={i_dv_rows[rr]}")

            # Verify clean conditional formatting (no amber warning CF on G/H; 1 red-error CF on I & K:L)
            cfs = {}
            for cf in root.findall(".//m:conditionalFormatting", NS):
                sq = cf.attrib.get("sqref", "")
                cfs[sq] = cfs.get(sq, 0) + len(cf.findall("m:cfRule", NS))
            for cf in root.findall(".//x14:conditionalFormatting", NS):
                sq_el = cf.find("xm:sqref", NS)
                if sq_el is not None and sq_el.text:
                    sq = sq_el.text.strip()
                    cfs[sq] = cfs.get(sq, 0) + len(cf.findall("x14:cfRule", NS))
            need(cfs.get(f"G2:G{active_last}", 0) == 0, f"{name}-cf-G-none")
            need(cfs.get(f"H2:H{active_last}", 0) == 0, f"{name}-cf-H-none")
            need(cfs.get(f"I2:I{active_last}", 0) == 1, f"{name}-cf-I-err-only")
            need(cfs.get(f"K2:L{active_last}", 0) == 1, f"{name}-cf-KL-err")

            duty_f = cells[f"F{last+4}"].find("m:f", NS).text
            need("COUNTIFS(" in duty_f and f"V33M{m}E" in duty_f and "설정!$B$15" in duty_f, f"{name}-duty-v34")

            # Verify no color/style bleed from column H summary cells into I{last+1}:I{last+4}
            for r in range(last + 1, last + 5):
                ic = cells.get(f"I{r}")
                if ic is not None and "s" in ic.attrib:
                    fid = xf_fill_ids[int(ic.attrib["s"])]
                    need(fill_types[fid] == "none", f"{name}-I{r}-no-fill-bleed got={fill_types[fid]}")

    print(f"V34_AUDIT_PASS sha256={file_sha} size={len(raw)} vba_sha256={vba_sha}")


if __name__ == "__main__":
    main()
