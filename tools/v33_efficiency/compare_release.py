"""Strict native release comparison, ignoring only workbook/VBA calculated metadata."""
import sys, openpyxl, hashlib, zipfile, json
from pathlib import Path
a,b=map(Path,sys.argv[1:])
wa,wb=[openpyxl.load_workbook(p,keep_vba=True) for p in (a,b)]
assert wa.sheetnames==wb.sheetnames
n=0; formulas=0; formatted=0
for name in wa.sheetnames:
 x,y=wa[name],wb[name]
 for k in set(x._cells)|set(y._cells):
  c,d=x.cell(*k),y.cell(*k)
  v=lambda c: (c.value.text,c.value.ref) if hasattr(c.value,'text') else c.value
  assert v(c)==v(d),(name,c.coordinate,v(c),v(d))
  assert c.data_type==d.data_type or (c.value is None and d.value is None),(name,c.coordinate,c.data_type,d.data_type)
  formulas+=c.data_type=='f'
  for attr in ['font','fill','border','alignment','number_format','protection']:
   from copy import copy
   assert copy(getattr(c,attr))==copy(getattr(d,attr)),(name,c.coordinate,attr)
  n+=1;formatted+=c.has_style
 assert str(x.data_validations)==str(y.data_validations),(name,'validation')
 assert str(x.sheet_view)==str(y.sheet_view),(name,'view')
 assert list(x.merged_cells.ranges)==list(y.merged_cells.ranges),(name,'merge')
 assert list(x.tables)==list(y.tables),(name,'tables')
 for key in x.tables:
  assert str(x.tables[key])==str(y.tables[key]),(name,'table',key)
 assert [(str(z.sqref),str(x.conditional_formatting[z])) for z in x.conditional_formatting]==[(str(z.sqref),str(y.conditional_formatting[z])) for z in y.conditional_formatting],(name,'conditionalFormatting')
assert [(k,v.attr_text) for k,v in wa.defined_names.items()]==[(k,v.attr_text) for k,v in wb.defined_names.items()]
print('EXACT_RELEASE_COMPARE',json.dumps(dict(sheets=len(wa.sheetnames),cells=n,formulas=formulas,formatted=formatted,sha=hashlib.sha256(b.read_bytes()).hexdigest()),ensure_ascii=False))
