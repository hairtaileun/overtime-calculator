#!/usr/bin/env python3
"""Read-only audit of the 2026-12-10 native Excel v3.3 release."""
import hashlib, zipfile, re
from xml.etree import ElementTree as ET
from pathlib import Path

P=Path("2026초과v3.3.xlsm")
NS={"x":"http://schemas.openxmlformats.org/spreadsheetml/2006/main"}
VBA_SHA="44740e36af066583fcf781c29b0ef36464233a550d3d02fcd7fba57a5bcdb79a"
EXPECTED_SHA="929b23bb2341e206ed2458c4ecc2d0f01f511876a21eb3711820233db460be82"
def need(x,msg):
    if not x: raise AssertionError(msg)
    print("V33_AUDIT_PASS",msg)
def coord(a):
    m=re.fullmatch(r"([A-Z]{1,3})([1-9][0-9]*)",a)
    if not m: raise ValueError(a)
    n=0
    for k in m[1]: n=n*26+ord(k)-64
    return n,int(m[2])
def colname(n):
    if not 1<=n<=16384: raise ValueError(n)
    s=""
    while n:
        n,r=divmod(n-1,26);s=chr(65+r)+s
    return s
# Quoted text and quoted worksheet names are opaque. Reference tokens
# adjacent to a function opening parenthesis or sheet delimiter are not cells.
ref_token=re.compile(r'"(?:[^"]|"")*"|\'(?:[^\']|\'\')*\'|(?<![\w.$])(\$?)([A-Z]{1,3})(\$?)([1-9][0-9]*)(?![\w.!]|\s*\()')
def translate_shared(f,source,target):
    x,y=coord(source);xx,yy=coord(target)
    def shift(m):
        if m[1] is None: return m[0]
        a,b=coord(m[2]+m[4])
        if a>16384 or b>1048576: return m[0]
        a+=0 if m[1] else xx-x
        b+=0 if m[3] else yy-y
        if not 1<=b<=1048576: raise ValueError("shared formula row out of range")
        return m[1]+colname(a)+m[3]+str(b)
    return ref_token.sub(shift,f)
def cells(doc):
    result={c.attrib['r']:c for c in doc.findall(".//x:sheetData/x:row/x:c",NS)}
    masters={}
    for addr,c in result.items():
        f=c.find("x:f",NS)
        if f is not None and f.get("t")=="shared" and f.text:
            key=f.attrib["si"]
            if key in masters: raise ValueError("duplicate shared formula master")
            masters[key]=(addr,f.text)
    for addr,c in result.items():
        f=c.find("x:f",NS)
        if f is not None and f.get("t")=="shared" and not f.text:
            master,text=masters[f.attrib["si"]]
            f.text=translate_shared(text,master,addr)
    return result
def formula(cell):
    f=cell.find("x:f",NS) if cell is not None else None
    return (f.text or "") if f is not None else ""
def labels(z):
    if "xl/sharedStrings.xml" not in z.namelist(): return []
    return ["".join(n.itertext()) for n in ET.fromstring(z.read("xl/sharedStrings.xml"))]
def content(cell,shared):
    if cell is None:return ""
    i=cell.find("x:is",NS)
    if i is not None:return "".join(i.itertext())
    v=cell.find("x:v",NS)
    if v is None:return ""
    return shared[int(v.text)] if cell.attrib.get("t")=="s" else (v.text or "")
def main():
    need(P.is_file(),"binary-exists")
    need(hashlib.sha256(P.read_bytes()).hexdigest()==EXPECTED_SHA,"pinned-native-release-sha256")
    with zipfile.ZipFile(P) as z:
        need(z.testzip() is None,"archive-CRC")
        need(len(z.namelist())==len(set(z.namelist())),"archive-unique-names")
        for name in z.namelist():
            if name.endswith((".xml",".rels",".vml")):ET.fromstring(z.read(name))
        need(hashlib.sha256(z.read("xl/vbaProject.bin")).hexdigest()==VBA_SHA,"native-updated-vba-digest")
        shared=labels(z)
        settings=cells(ET.fromstring(z.read("xl/worksheets/sheet1.xml")))
        need(content(settings["B2"],shared)=="8","daily-cap-8")
        need(content(settings["B3"],shared)=="67","monthly-hours-cap-67")
        need(content(settings["B7"],shared)=="25","monthly-meal-cap-25")
        need(content(settings["B8"],shared)=="177","quarter-hours-cap-177-retained")
        need(content(settings["B9"],shared)=="60","quarter-meals-cap-60")
        need("분기급량" in content(settings["A9"],shared),"quarter-meal-setting-caption")
        need(content(settings["A10"],shared)=="현업여부","employment-mode-setting-caption")
        need(content(settings["B10"],shared)=="비현업","employment-mode-default-non-field")
        settings_doc=ET.fromstring(z.read("xl/worksheets/sheet1.xml"))
        setting_dvs=[v for v in settings_doc.iter() if v.tag.rsplit("}",1)[-1]=="dataValidation"]
        need(any(v.attrib.get("sqref")=="B10" and "현업,비현업" in "".join(v.itertext()) for v in setting_dvs),"employment-mode-dropdown")
        dxfs=ET.fromstring(z.read("xl/styles.xml")).find("x:dxfs",NS)
        need(dxfs is not None and len(dxfs)>=1,"conditional-style-present")
        gray_ids={i for i,x in enumerate(dxfs) if "FFE0E0E0" in ET.tostring(x,encoding="unicode")}
        need(bool(gray_ids),"grayscale-fill-is-black-white")
        year_total=0
        for m in range(1,13):
            daycount=29 if m==2 else 30 if m in (4,6,9,11) else 31
            summary=daycount+2
            doc=ET.fromstring(z.read(f"xl/worksheets/sheet{m+2}.xml"))
            d=cells(doc)
            allrefs=[c.attrib["r"] for c in doc.findall(".//x:sheetData/x:row/x:c",NS)]
            need(len(allrefs)==len(set(allrefs)),f"{m}-no-duplicate-cell-addresses")
            need(content(d["E1"],shared)=="제외시간",f"{m}-exclusion-header")
            need(content(d["F1"],shared)=="일일초과",f"{m}-daily-header")
            for row in range(2,daycount+2):
                a,b=formula(d.get(f"E{row}")),formula(d.get(f"F{row}"))
                need(a==f'IF($B{row}="평일",TIME(1,0,0),0)', f"{m}-{row}-editable-default")
                need(f"$E{row}" in b and "TIME(9,0,0)" in b and "TIME(10,0,0)" not in b and "설정!$B$2" in b,f"{m}-{row}-deduct-and-cap")
                year_total+=1
            need(f"SUM(F2:F{summary-1})" in formula(d.get(f"F{summary}")),f"{m}-monthly-hours-total")
            # Meal counts are capped identically for field and nonfield staff.
            # Each H-summary references monthly B7, quarterly B9 and only
            # the previous recognized H-summary cells in its own quarter.
            meal_accepted=formula(d.get(f"H{summary}"))
            meal_under=formula(d.get(f"H{summary+1}"))
            meal_excess=formula(d.get(f"H{summary+2}"))
            need("설정!$B$7" in meal_accepted and "설정!$B$9" in meal_accepted,
                 f"{m}-monthly-and-quarterly-meal-ceilings-linked")
            need("설정!$B$10" not in meal_accepted,f"{m}-meal-caps-identical-field-and-nonfield")
            need(f"SUM(G2:H{summary-1})" in meal_accepted,f"{m}-meal-raw-daily-sum")
            need(f"H{summary}" in meal_under,f"{m}-meal-under-recognized")
            need(f"SUM(G2:H{summary-1})" in meal_excess,f"{m}-meal-excess-raw")
            mfirst=((m-1)//3)*3+1
            for pm in range(mfirst,m):
                pday=29 if pm==2 else 30 if pm in (4,6,9,11) else 31
                expected_ref=f"'{pm}월'!$H$"+str(pday+2)
                need(expected_ref in meal_accepted,f"{m}-remaining-quarter-meals-reference-{pm}")
            for n in range(m,min(mfirst+3,13)):
                nday=29 if n==2 else 30 if n in (4,6,9,11) else 31
                check_ref=f"'{n}월'!$H$"+str(nday+2)
                need(check_ref not in meal_accepted,f"{m}-no-current-or-future-meal-ref-{n}")
            need(f"$F2" in formula(d.get("G2")),f"{m}-holiday-meal-uses-recognized-hours")
            sqrefs=" ".join(x.attrib.get("sqref","") or (x.text or "") for x in doc.iter() if x.tag.rsplit("}",1)[-1] in ("dataValidation","sqref"))
            need("J1:J1048576" in sqrefs,f"{m}-meal-shop-dropdown-shifted")
            # Every calendar month must apply *both* ceilings for non-field
            # staff and the ordinary monthly ceiling for field staff.
            caprow=17 if m%3==0 else 1
            cap=formula(d.get(f"M{caprow}"))
            consumed=formula(d.get(f"M{caprow+1}"))
            if m%3:
                need(all(not content(d.get(a),shared) and not formula(d.get(a)) for a in ("L17","M17","L18","M18")),f"{m}-old-summary-cleared")
            need('IF(설정!$B$10="현업"' in cap,f"{m}-field-duty-mode-switch")
            need("설정!$B$3" in cap and "설정!$B$8" in cap and "MIN(" in cap,f"{m}-monthly-and-quarterly-both-limits")
            need(consumed==f"MIN(MAX(0,F{summary}),M{caprow})",f"{m}-recognized-min-of-month-total-and-applied-cap")
            need(formula(d.get(f"F{summary+1}"))==f"MAX(0,$M${caprow}-F{summary})",f"{m}-monthly-under-combined-cap")
            need(formula(d.get(f"F{summary+2}"))==f"MAX(0,F{summary}-$M${caprow})",f"{m}-monthly-over-combined-cap")
            need(content(d[f"L{caprow}"],shared)=="월상한시간",f"{m}-applied-cap-caption")
            need(content(d[f"L{caprow+1}"],shared)=="월인정시간",f"{m}-monthly-recognized-caption")
            start=((m-1)//3)*3+1
            for previous in range(start,m):
                need(f"'{previous}월'!$M${18 if previous%3==0 else 2}" in cap,f"{m}-quarter-balance-uses-recognized-month-{previous}")
            # Never subtract the current month or a future month's recognition.
            for nextmonth in range(m,min(start+3,13)):
                need(f"'{nextmonth}월'!$M${18 if nextmonth%3==0 else 2}" not in cap,f"{m}-no-current-or-future-quarter-dependency-{nextmonth}")
            if m in (3,6,9,12):
                previous=[f"{n}월" for n in range(m-2,m+1)]
                need("설정!$B$8" in formula(d["M1"]),f"{m}-hours-quarter-cap-preserved")
                for row in range(1,8):
                    need(formula(d[f"M{row}"]).startswith('IF(설정!$B$10="현업","",'),f"{m}-quarter-hours-unused-if-field-{row}")
                # Quarter panel must use each month's capped recognition
                # rather than raw daily input totals, including first and second month.
                for pidx,ref_month in enumerate(range(m-2,m+1),start=2):
                    expected='IF(설정!$B$10="현업","",' + f"'{ref_month}월'!$M${18 if ref_month%3==0 else 2})"
                    need(formula(d[f"M{pidx}"])==expected,
                         f"{m}-quarter-counts-recognized-month-{ref_month}")
                need("설정!$B$10" in formula(d["M16"]) and content(d["L16"],shared)=="분기초근 적용",f"{m}-inactive-indicator")
                cfs=[c for c in doc.iter() if c.tag.rsplit("}",1)[-1]=="conditionalFormatting" and c.attrib.get("sqref")=="L1:M8"]
                need(len(cfs)==1,f"{m}-quarter-conditional-grayscale-panel")
                rules=[p for p in cfs[0] if p.tag.rsplit("}",1)[-1]=="cfRule"]
                need(len(rules)==1 and int(rules[0].attrib["dxfId"]) in gray_ids and '$M$16="미사용(현업)"' in "".join(rules[0].itertext()),f"{m}-quarter-gray-conditional-rule")
                need("설정!$B$9" in formula(d["M9"]),f"{m}-meal-quarter-cap")
                for i,n in enumerate(previous,start=10):
                    monthnum=int(n[:-1])
                    ndays=29 if monthnum==2 else 30 if monthnum in (4,6,9,11) else 31
                    need(formula(d[f"M{i}"])==f"'{n}'!$H${ndays+2}",f"{m}-quarter-month-{n}-recognized-meal-row-{ndays+2}")
                need("SUM(M10:M12)" in formula(d["M13"]),f"{m}-quarter-meal-total")
                need("M9-M13" in formula(d["M14"]),f"{m}-quarter-meal-under")
                over=formula(d["M15"])
                need("MAX(0,SUM(" in over and "-M9" in over,f"{m}-quarter-meal-over-reports-quarter-only-excess")
                for pm in range(m-2,m+1):
                    need(f"'{pm}월'!$G$2:" in over,f"{m}-quarter-excess-raw-month-{pm}")
        need(year_total==366,"calendar-366-formulas")
        meal=cells(ET.fromstring(z.read("xl/worksheets/sheet2.xml")))
        u=formula(meal.get("O2"))
        for month in range(1,13):
            need(f"'{month}월'!J:J" in u and f"'{month}월'!K:K" in u,f"{month}-meal-consumption-range-remapped")
        w=z.read("xl/workbook.xml").decode("utf-8")
        wb=ET.fromstring(w)
        need([x.attrib["name"] for x in wb.findall("x:sheets/x:sheet",NS)]==["설정","급량"]+[f"{m}월" for m in range(1,13)],"sheet-names-order")
        calc=wb.find("x:calcPr",NS)
        need(calc is not None and calc.get("calcMode","auto")=="auto" and calc.get("forceFullCalc")=="1","excel-auto-full-recalc")
        need(not any(c.get("t")=="e" for i in range(1,15) for c in cells(ET.fromstring(z.read(f"xl/worksheets/sheet{i}.xml"))).values()),"no-cached-cell-errors")
    print("V33_AUDIT_RESULT",hashlib.sha256(P.read_bytes()).hexdigest(),P.stat().st_size)
if __name__=="__main__":main()
