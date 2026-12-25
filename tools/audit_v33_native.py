#!/usr/bin/env python3
"""Read-only audit of the native Excel v3.3 release with independent quarter switches."""
import hashlib, zipfile, re, sys
from xml.etree import ElementTree as ET
from pathlib import Path

P=Path("2027초과v3.3.xlsm")
NS={"x":"http://schemas.openxmlformats.org/spreadsheetml/2006/main"}
VBA_SHA="a42ae5a22de6ea71f429c83d4df68900ea09a32461c32293b34732cba99b3ad6"
EXPECTED_SHA="0a9e824e96e67c79cd49b692c45a430a04189e09c4d4f64b52a114dbff36dc5a"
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
    from datetime import date
    need(P.is_file(),"binary-exists")
    need(hashlib.sha256(P.read_bytes()).hexdigest()==EXPECTED_SHA,"pinned-release")
    holidays={"0101","0208","0209","0301","0503","0505","0513","0719","0816","0914","0915","0916","1004","1011","1227"}
    with zipfile.ZipFile(P) as z:
        need(z.testzip() is None and len(z.namelist())==len(set(z.namelist())),"zip-integrity")
        for name in z.namelist():
            if name.endswith((".xml",".rels",".vml")): ET.fromstring(z.read(name))
        need(hashlib.sha256(z.read("xl/vbaProject.bin")).hexdigest()==VBA_SHA,"VBA-digest")
        need(any(b"RegenerateAllMonthB" in z.read(n) for n in z.namelist() if n.endswith(".vml")),"button-binding")
        shared=labels(z)
        w=ET.fromstring(z.read("xl/workbook.xml"))
        need([x.attrib["name"] for x in w.findall("x:sheets/x:sheet",NS)]==["설정","급량"]+[f"{m}월" for m in range(1,13)],"14-sheets")
        need(any(n.get("name")=="V33Vendors" for n in w.findall("x:definedNames/x:definedName",NS)),"vendor-name")
        names={n.get("name"):n.text for n in w.findall("x:definedNames/x:definedName",NS)}
        for m in range(1,13):
            last=30 if m==2 else 31 if m in (4,6,9,11) else 32
            for c in "ABCDEJK":
                need(names.get(f"V33M{m}{c}")==f"INDEX('{m}월'!${c}:${c},2):INDEX('{m}월'!${c}:${c},{last})",f"fixed-physical-range-{m}-{c}")
        need(not any(n.startswith("xl/externalLinks/") for n in z.namelist()),"no-external-links")
        need("_xlnm._FilterDatabase" not in names,"no-legacy-filter-name")
        styles=ET.fromstring(z.read("xl/styles.xml")); xfs=list(styles.find("x:cellXfs",NS)); borders=list(styles.find("x:borders",NS))
        def xf(c,default=0):return xfs[int(c.get("s",default))] if c is not None else xfs[default]
        def border(style):return borders[int(style.get("borderId","0"))]
        def plain(style):
            b=border(style)
            return not any(e.get("style") for e in b) and b.get("diagonalUp","0")!="1" and b.get("diagonalDown","0")!="1"
        def centered(style):
            a=style.find("x:alignment",NS)
            return a is not None and a.get("horizontal")=="center"
        count=days=0
        for i in range(1,15):
            doc=ET.fromstring(z.read(f"xl/worksheets/sheet{i}.xml"))
            d=cells(doc)
            need(doc.find("x:sheetProtection",NS) is None,f"editable-sheet-{i}")
            need(all(v.get("showGridLines","1")=="1" for v in doc.findall("x:sheetViews/x:sheetView",NS)),f"gridlines-{i}")
            need(all(v.get("showInputMessage","0")!="1" for v in doc.findall("x:dataValidations/x:dataValidation",NS)),f"no-input-memos-{i}")
            need(not any(c.get("t")=="e" for c in d.values()),f"no-cached-errors-{i}")
            need(doc.find("x:sheetViews/x:sheetView/x:pane",NS) is None,f"no-freeze-{i}")
            need(not any("#REF!" in formula(c) for c in d.values()),f"no-broken-reference-{i}")
            expected_selection="B1" if i==1 else "A2" if i==2 else "C2"
            need(doc.find("x:sheetViews/x:sheetView/x:selection",NS).get("activeCell")==expected_selection,f"entry-selection-{i}")
            b=border(xf(d.get("A1")))
            need(b.get("diagonalUp","0")!="1" and b.get("diagonalDown","0")!="1",f"no-diagonal-A1-{i}")
            def v(a):return content(d.get(a),shared)
            def f(a):return formula(d.get(a))
            if i==1:
                for a,e in {"B1":"2027","B2":"8","B3":"67","B6":"예","B7":"20","B8":"177","B9":"60","B10":"아니오","B11":"아니오","B12":"예","B13":"정상","B14":"정상","B15":"정상","B16":"2027"}.items():need(v(a)==e,a)
                need(v("A12")==v("E13")=="현업 초근계산","field-mode-label")
                need(abs(float(v("B4"))-4/24)<1e-9 and abs(float(v("B5"))-20/24)<1e-9,"recognition-hours")
                need(all(centered(xf(d.get(f"B{r}"))) for r in range(1,17)),"settings-center")
                need(xf(d.get("B8")).get("numFmtId")=="1","quarter-integer-display")
                for col,expected in (("F",["2027","8","67","0.16666666666666666","0.833333333333333","예","20","177","60","아니오","아니오","예"]),("G",["2027","8","67","0.25","0.958333333333333","아니오","20","177","60","아니오","예","아니오"])):
                    for j,e in enumerate(expected):
                        x=v(f"{col}{j+2}")
                        need(abs(float(x)-float(e))<1e-9 if j in (3,4) else x==e,f"preset-{col}-{j+2}")
            elif i==2:
                need(any(n.startswith("xl/tables/table") for n in z.namelist()),"expandable-vendor-table")
                need("SUMPRODUCT" in f("O2") and "IFERROR" in f("O2") and "V33Vendors" in f("O2"),"exact-literal-vendor")
                need("INT(IFERROR(B2:N2*1,0))" in f("P2"),"ledger-balance-integer-guard")
                vendors=[v(f"A{r}") for r in range(2,31) if v(f"A{r}")]
                opts=[v(f"AA{r}") for r in range(2,2+len(vendors))]
                need(vendors==opts and names.get("V33VendorOptions")==f"급량!$AA$2:$AA${len(vendors)+1}","compact-vendor-options")
                need(any(int(c.get("min"))<=27<=int(c.get("max")) and c.get("hidden")=="1" for c in doc.findall("x:cols/x:col",NS)),"hidden-vendor-options-col")
                need(all(f"V33M{m}K" in f("O2") and f"V33M{m}J" in f("O2") for m in range(1,13)),"all-ledger-month-anchors")
                need(all(not v(f"{c}{r}") for c in "BCDEFGHIJKLMNQ" for r in range(2,31)),"clean-ledger")
            else:
                m=i-2; last=30 if m==2 else 31 if m in (4,6,9,11) else 32
                need(doc.find("x:autoFilter",NS) is None,f"no-month-filter-{m}")
                need(all(f"V33M{m}{c}" in f(f"F{last+4}") for c in "ABCDE"),f"fixed-duty-range-{m}")
                need(any(v.find("x:formula1",NS) is not None and v.find("x:formula1",NS).text=="V33VendorOptions" for v in doc.findall("x:dataValidations/x:dataValidation",NS)),f"compact-vendor-validation-{m}")
                need(not any(v(a) or f(a) for a in d if re.fullmatch(r"[NO]\d+",a)),f"diagnostic-columns-removed-{m}")
                need(all(v(f"E{last+1+i}")==label and not v(f"D{last+1+i}") for i,label in enumerate(("인정초근","상한미달","상한초과","휴근"))),f"summary-labels-{m}")
                need(all(centered(xf(d.get(f"E{last+1+i}"))) for i in range(4)),f"summary-center-{m}")
                need(v(f"G{last+1}")=="인정급량" and v(f"G{last+4}")=="발생급량",f"meal-summary-label-{m}")
                need("설정!$B$6" in f(f"E{last+4}") and "SUMPRODUCT" in f(f"F{last+4}"),f"duty-conditional-{m}")
                need(f"V33M{m}C<=TIME(9,0,0)" in f(f"F{last+4}") and f"V33M{m}D>=TIME(18,0,0)" in f(f"F{last+4}") and f'V33M{m}D<>""' in f(f"F{last+4}"),f"duty-full-day-{m}")
                cols=doc.findall("x:cols/x:col",NS)
                for k in (10,11):
                    defaults=[int(c.get("style","0")) for c in cols if int(c.get("min"))<=k<=int(c.get("max"))]
                    need(all(plain(xfs[j]) for j in defaults),f"column-border-none-{m}-{k}")
                need(all(plain(xf(c)) for a,c in d.items() if re.fullmatch(r"[JK]\d+",a) and coord(a)[1]>=51),f"tail-no-border-{m}")
                if m%3==0:
                    need(v("L1")=="월상한시간" and v("L2")=="월인정시간" and all(not v(f"{c}{r}") and f(f"{c}{r}") for c in "LM" for r in range(3,17)) and all(not v(f"{c}{r}") and not f(f"{c}{r}") for c in "LM" for r in (17,18)),f"quarter-compact-default-{m}")
                for r in range(2,last+1):
                    need(all(not v(f"{c}{r}") for c in "CDIJK"),f"clean-{m}-{r}")
                    need(f(f"E{r}")==f'IF($B{r}="평일",TIME(1,0,0),0)',f"exclusion-{m}-{r}")
                    need(all(f(f"{c}{r}") for c in "FGH"),f"formula-{m}-{r}")
                    need(f(f"F{r}").count('설정!$B$12="아니오"')==2 and '설정!$B$12="예"' not in f(f"F{r}"),f"field-mode-formula-{m}-{r}")
                    need(all("INDEX($A:$A,ROW())" in f(f"{c}{r}") and "INDEX($C:$C,ROW())" in f(f"{c}{r}") for c in "FGH"),f"fixed-daily-references-{m}-{r}")
                    if m==2 and r==30:need(v(f"B{r}")=="" and v(f"A{r}")=="","nonleap-empty");continue
                    dt=date(2027,m,r-1)
                    need(not f(f"A{r}") and int(float(v(f"A{r}")))==(dt-date(1899,12,30)).days,f"numeric-date-{m}-{r}")
                    holiday=dt.weekday()>=5 or dt.strftime("%m%d") in holidays
                    need(v(f"B{r}")==("휴일" if holiday else "평일"),f"calendar-{m}-{r}")
                    count+=holiday;days+=1
                need("설정!$B$14" in f(f"H{last+1}") and "설정!$B$15" in f("M1"),f"independent-settings-{m}")
                need(f(f"F{last+1}")==f'SUM(F2:F{last})+IF(AND(설정!$B$13="정상",설정!$B$12="아니오"),TIME(10,0,0),0)',f"nonfield-fixed-10h-{m}")
        need(days==365 and count==119,"calendar-365-days-119-holidays")
    print("V33_AUDIT_RESULT",hashlib.sha256(P.read_bytes()).hexdigest(),P.stat().st_size)
if __name__=="__main__":main()



