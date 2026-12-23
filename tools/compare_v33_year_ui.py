import sys,zipfile
from xml.etree import ElementTree as ET
from audit_v33_native import cells,labels,content,formula
a,b=map(zipfile.ZipFile,sys.argv[1:3]);n=0;diff=[]
for i in range(1,15):
 p=f'xl/worksheets/sheet{i}.xml'
 aa,bb=[cells(ET.fromstring(z.read(p))) for z in (a,b)];la,lb=labels(a),labels(b)
 for addr in sorted(set(aa)|set(bb)):
  f1,f2=formula(aa.get(addr)),formula(bb.get(addr))
  v1,v2=content(aa.get(addr),la),content(bb.get(addr),lb)
  if i==1 and addr=='B12':
   assert f2==f1.replace('B1=V33GeneratedYear,',''),(addr,f1,f2)
   continue
  if i==1 and addr in ('G11','G12','E17'):continue
  if f1!=f2:diff.append((i,addr,'formula',f1[:300],f2[:300]))
  elif f1:n+=1
  elif v1!=v2:diff.append((i,addr,'value',v1,v2))
print('UNCHANGED_FORMULAS',n,'DIFF',len(diff));print(*diff[:40],sep='\n')
assert not diff