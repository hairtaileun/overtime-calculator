"""Compare native v3.3 guide-only edit against predecessor, including cached values."""
import sys, openpyxl, hashlib, zipfile, json
from copy import copy
from pathlib import Path
from xml.etree import ElementTree as ET
orig,new=map(Path,sys.argv[1:]);wa,wb=[openpyxl.load_workbook(p,keep_vba=True) for p in (orig,new)];va,vb=[openpyxl.load_workbook(p,data_only=True) for p in (orig,new)]
assert wa.sheetnames==wb.sheetnames
assert str(wa.calculation)==str(wb.calculation),(wa.calculation,wb.calculation)
def allowed(name,r,c):return name=='설정' and ((1<=r<=12 and 8<=c<=11) or (14<=r<=54 and 5<=c<=11))
def val(c):return (c.value.text,c.value.ref) if hasattr(c.value,'text') else c.value
def dimension_equal(a,b):
 da,db=dict(a),dict(b);da.pop('style',None);db.pop('style',None);da.pop('s',None);db.pop('s',None)
 return da==db and all(copy(getattr(a,k))==copy(getattr(b,k)) for k in ('font','fill','border','alignment','number_format','protection'))
counts={'sheets':14,'untouched_cells':0,'formulas':0,'untouched_styles':0,'guide_text_cells':0}
for name in wa.sheetnames:
 x,y=wa[name],wb[name]
 for k in set(x._cells)|set(y._cells):
  c,d=x.cell(*k),y.cell(*k)
  if c.data_type=='f' or d.data_type=='f':
   assert c.data_type==d.data_type and val(c)==val(d),(name,c.coordinate,'formula');counts['formulas']+=1
  if allowed(name,*k):
   if d.value is not None:counts['guide_text_cells']+=1
   continue
  assert val(c)==val(d),(name,c.coordinate,val(c),val(d))
  assert va[name].cell(*k).value==vb[name].cell(*k).value,(name,c.coordinate,'cache',va[name].cell(*k).value,vb[name].cell(*k).value)
  assert c.data_type==d.data_type or (c.value is None and d.value is None),(name,c.coordinate,'type')
  for at in ['font','fill','border','alignment','number_format','protection']:
   assert copy(getattr(c,at))==copy(getattr(d,at)),(name,c.coordinate,at)
  assert (c.hyperlink.target if c.hyperlink else None)==(d.hyperlink.target if d.hyperlink else None),(name,c.coordinate,'hyperlink')
  counts['untouched_cells']+=1;counts['untouched_styles']+=c.has_style
 assert str(x.data_validations)==str(y.data_validations),(name,'validation')
 assert str(x.sheet_view)==str(y.sheet_view),(name,'view')
 for k in set(x.column_dimensions)|set(y.column_dimensions):
  assert dimension_equal(x.column_dimensions[k],y.column_dimensions[k]),(name,k,'width')
 for k in set(x.row_dimensions)|set(y.row_dimensions):
  if name=='설정' and 16<=k<=54:continue
  assert dimension_equal(x.row_dimensions[k],y.row_dimensions[k]),(name,k,'height')
 for at in ['sheet_format','sheet_properties','protection','page_setup','page_margins','print_options','auto_filter','print_area','print_title_rows','print_title_cols']:
  a=getattr(x,at,None);b=getattr(y,at,None);assert repr(a)==repr(b),(name,at)
 assert {str(z) for z in x.merged_cells.ranges if not allowed(name,z.min_row,z.min_col)}=={str(z) for z in y.merged_cells.ranges if not allowed(name,z.min_row,z.min_col)},(name,'merges')
 assert list(x.tables)==list(y.tables),(name,'tables')
 for key in x.tables:assert str(x.tables[key])==str(y.tables[key]),(name,'table',key)
 assert [(str(z.sqref),str(x.conditional_formatting[z])) for z in x.conditional_formatting]==[(str(z.sqref),str(y.conditional_formatting[z])) for z in y.conditional_formatting],(name,'conditionalFormatting')
assert [(k,v.attr_text) for k,v in wa.defined_names.items()]==[(k,v.attr_text) for k,v in wb.defined_names.items()]
assert [z.name for z in wa._named_styles]==[z.name for z in wb._named_styles]
with zipfile.ZipFile(orig) as a,zipfile.ZipFile(new) as b:
 for part in ('xl/vbaProject.bin','xl/drawings/vmlDrawing1.vml','xl/worksheets/_rels/sheet1.xml.rels'):
  assert a.read(part)==b.read(part),(part,'binary mismatch')
 assert b.testzip() is None
 counts['vba_sha256']=hashlib.sha256(b.read('xl/vbaProject.bin')).hexdigest()
 for n in b.namelist():
  if n.endswith(('.xml','.rels','.vml')):ET.fromstring(b.read(n))
counts['sha256']=hashlib.sha256(new.read_bytes()).hexdigest()
assert counts['formulas']==1778
print('GUIDE_EXACT_COMPARE',json.dumps(counts,ensure_ascii=False))
