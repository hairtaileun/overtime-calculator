import sys,zipfile
from xml.etree import ElementTree as ET
from audit_v33_polish import cells,labels,content,formula
a,b=map(zipfile.ZipFile,sys.argv[1:3]);n=0;diff=[]
for i in range(1,15):
 p=f'xl/worksheets/sheet{i}.xml'
 aa,bb=[cells(ET.fromstring(z.read(p))) for z in (a,b)];la,lb=labels(a),labels(b)
 for addr in sorted(set(aa)|set(bb)):
  f1,f2=formula(aa.get(addr)),formula(bb.get(addr))
  v1,v2=content(aa.get(addr),la),content(bb.get(addr),lb)
  if i in (5,8,11,14) and addr in ('L17','L18','M17','M18'):
   assert f1 and not f2 and not v2,(i,addr,f1,f2,v2)
   continue
  if i==1 and addr=='E31':continue
  if f1!=f2:diff.append((i,addr,'formula',f1[:300],f2[:300]))
  elif f1:n+=1
  elif v1!=v2:diff.append((i,addr,'value',v1,v2))
print('UNCHANGED_FORMULAS',n,'DIFF',len(diff));print(*diff[:40],sep='\n')
assert not diff