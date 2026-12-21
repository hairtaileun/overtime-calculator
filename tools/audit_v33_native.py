#!/usr/bin/env python3
"""Read-only audit of the native Excel v3.3 release with independent quarter switches."""
import hashlib, zipfile, re, sys
from xml.etree import ElementTree as ET
from pathlib import Path

P=Path("2026초과v3.3.xlsm")
NS={"x":"http://schemas.openxmlformats.org/spreadsheetml/2006/main"}
VBA_SHA="80935e935aae2faab1810fdbec5b46e7e90162f43a91da65d8c415b357b86217"
EXPECTED_SHA="b480185e63e43249ad3b717de0dabd9b1396ea82cdf43a77e7fa04a8200b27b3"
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
def audit_delta(source):
    """Compare non-cached cell contents to the exact prior Excel release."""
    with zipfile.ZipFile(source) as before, zipfile.ZipFile(P) as after:
        for n in range(1,15):
            path=f"xl/worksheets/sheet{n}.xml"
            a,b=(cells(ET.fromstring(z.read(path))) for z in (before,after))
            sa,sb=labels(before),labels(after)
            if n==1:
                allowed={"A8","B7","A10","B10","A11","B11","E1","E9","E10","E24","E27","E28","E29"}
            elif n==2:
                allowed=set()
            else:
                m=n-2
                days=29 if m==2 else 30 if m in (4,6,9,11) else 31
                row=days+2
                allowed={f"H{x}" for x in range(row,row+3)}
                allowed.add("M17" if m%3==0 else "M1")
                if m%3==0:
                    allowed.update({"L5","L8","L16","M1","M2","M3","M4","M5","M6","M7","M8","M9","M14","M15","M16"})
            def value(d,k,ss):
                c=d.get(k)
                f=formula(c)
                return ("formula",f) if f else ("value",content(c,ss))
            changed={k for k in set(a)|set(b) if value(a,k,sa)!=value(b,k,sb)}
            need(changed <= allowed,f"sheet-{n}-scoped-cell-delta: {sorted(changed-allowed)}")
        need("xl/vbaProject.bin" in after.namelist(),"macro-project-retained")
        need("xl/drawings/vmlDrawing1.vml" in after.namelist() and b"RegenerateAllMonthB" in after.read("xl/drawings/vmlDrawing1.vml"),"regenerate-button-retained")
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
        need(content(settings["B7"],shared)=="20","monthly-meal-cap-20")
        need(content(settings["B8"],shared)=="177","quarter-hours-cap-177-retained")
        need(content(settings["B9"],shared)=="60","quarter-meals-cap-60")
        need("분기급량" in content(settings["A9"],shared),"quarter-meal-setting-caption")
        for addr,caption in (("10","급량분기상한적용"),("11","초근분기상한적용")):
            need(content(settings["A"+addr],shared)==caption,f"quarter-switch-caption-{addr}")
            need(content(settings["B"+addr],shared)=="아니오",f"quarter-switch-default-off-{addr}")
        settings_doc=ET.fromstring(z.read("xl/worksheets/sheet1.xml"))
        setting_dvs=[v for v in settings_doc.iter() if v.tag.rsplit("}",1)[-1]=="dataValidation"]
        for addr in ("B10","B11"):
            need(any(addr in v.attrib.get("sqref","").split() and "예,아니오" in "".join(v.itertext()) for v in setting_dvs),f"quarter-switch-dropdown-{addr}")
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
            # Monthly meal cap is always active, quarterly independently controlled by B10.
            # The quarterly balance uses only previous recognized months of the same quarter.
            meal_accepted=formula(d.get(f"H{summary}"))
            meal_under=formula(d.get(f"H{summary+1}"))
            meal_excess=formula(d.get(f"H{summary+2}"))
            need("설정!$B$7" in meal_accepted and "설정!$B$9" in meal_accepted,
                 f"{m}-monthly-and-quarterly-meal-ceilings-linked")
            need('IF(설정!$B$10="예",' in meal_accepted and "설정!$B$11" not in meal_accepted,f"{m}-independent-meal-switch")
            need('IF(설정!$B$10="예",' in meal_under and "설정!$B$11" not in meal_under,f"{m}-meal-under-switch")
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
            # Every month uses the monthly hours cap, and B11 alone controls the quarterly cap.
            caprow=17 if m%3==0 else 1
            cap=formula(d.get(f"M{caprow}"))
            consumed=formula(d.get(f"M{caprow+1}"))
            if m%3:
                need(all(not content(d.get(a),shared) and not formula(d.get(a)) for a in ("L17","M17","L18","M18")),f"{m}-old-summary-cleared")
            need('IF(설정!$B$11="예",' in cap and "설정!$B$10" not in cap,f"{m}-independent-overtime-switch")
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
                for row in (1,6,7):
                    need(formula(d[f"M{row}"]).startswith('IF(설정!$B$11="예",'),f"{m}-hours-cap-metric-switch-{row}")
                need("설정!$B$8" in formula(d["M1"]),f"{m}-hours-quarter-cap-preserved")
                for pidx,ref_month in enumerate(range(m-2,m+1),start=2):
                    expected=f"'{ref_month}월'!$M${18 if ref_month%3==0 else 2}"
                    need(formula(d[f"M{pidx}"])==expected,f"{m}-quarter-counts-recognized-month-{ref_month}")
                need(formula(d["M5"])=="SUM(M2:M4)",f"{m}-hours-quarter-total-always-visible")
                need(formula(d["M8"])=="설정!$B$11" and content(d["L8"],shared)=="초근분기상한적용",f"{m}-hour-switch-indicator")
                need(formula(d["M16"])=="설정!$B$10" and content(d["L16"],shared)=="급량분기상한적용",f"{m}-meal-switch-indicator")
                for sqref,ref in (("L1:M1","8"),("L6:M7","8"),("L9:M9","16"),("L14:M15","16")):
                    cfs=[c for c in doc.iter() if c.tag.rsplit("}",1)[-1]=="conditionalFormatting" and sqref in c.attrib.get("sqref","").split()]
                    need(len(cfs)==1,f"{m}-conditional-gray-{sqref}")
                    rules=[p for p in cfs[0] if p.tag.rsplit("}",1)[-1]=="cfRule"]
                    need(len(rules)==1 and int(rules[0].attrib["dxfId"]) in gray_ids and f'$M${ref}="아니오"' in "".join(rules[0].itertext()),f"{m}-gray-rule-{sqref}")
                for row in (9,14,15):
                    need(formula(d[f"M{row}"]).startswith('IF(설정!$B$10="예",'),f"{m}-meal-cap-metric-switch-{row}")
                need("설정!$B$9" in formula(d["M9"]),f"{m}-meal-quarter-cap")
                for pm in range(m-2,m+1):
                    pday=29 if pm==2 else 30 if pm in (4,6,9,11) else 31
                    need(f"'{pm}월'!$F${pday+2}" in formula(d["M7"]),f"{m}-quarter-hour-excess-source-{pm}")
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
if __name__=="__main__":
    main()
    if len(sys.argv)>1:audit_delta(sys.argv[1])
