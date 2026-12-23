"""Guide-only OOXML edit. Preserve every other ZIP part exactly."""
from pathlib import Path
from zipfile import ZipFile
from lxml import etree as E
from copy import deepcopy
import json,re,sys
src,out,manifest=map(Path,sys.argv[1:])
doc=json.loads(manifest.read_text())
NS='http://schemas.openxmlformats.org/spreadsheetml/2006/main'
def q(tag): return '{'+NS+'}'+tag
def el(tag,**attrs):return E.Element(q(tag),{k:str(v) for k,v in attrs.items()})
def child(parent,tag,**attrs):x=el(tag,**attrs);parent.append(x);return x
def xml(t):return E.tostring(t,encoding='UTF-8',xml_declaration=True,standalone=True)
def colnum(s):return ord(s[0])-64
with ZipFile(src) as z:
 sheets=E.fromstring(z.read('xl/worksheets/sheet1.xml'));sty=E.fromstring(z.read('xl/styles.xml'));sst=E.fromstring(z.read('xl/sharedStrings.xml'))
 sd=sheets.find(q('sheetData'));rows={int(x.get('r')):x for x in sd};merges=sheets.find(q('mergeCells'))
 cells={x.get('r'):x for row in sd for x in row if x.tag==q('c')}
 def appendstyle(kind,x):
  tab=sty.find(q(kind));idx=len(tab);tab.append(x);tab.set('count',str(len(tab)));return idx
 def createfill(color):
  f=el('fill');p=child(f,'patternFill',patternType='solid');child(p,'fgColor',rgb='FF'+color);child(p,'bgColor',indexed='64');return appendstyle('fills',f)
 def createborder(sides,color):
  b=el('border')
  for side in ('left','right','top','bottom','diagonal'):
   e=child(b,side,**({'style':'thin'} if side in sides else {}))
   if side in sides:child(e,'color',rgb='FF'+color)
  return appendstyle('borders',b)
 def createxf(font=14,fill=0,border=0,align='left',numfmt=0):
  attrs=dict(numFmtId=numfmt,fontId=font,fillId=fill,borderId=border,xfId=0,applyFont=1,applyAlignment=1)
  if fill:attrs['applyFill']=1
  if border:attrs['applyBorder']=1
  if numfmt:attrs['applyNumberFormat']=1
  e=el('xf',**attrs);child(e,'alignment',horizontal=align,vertical='center',wrapText=1);return appendstyle('cellXfs',e)
 strong=deepcopy(sty.find(q('fonts'))[15]);strong.find(q('sz')).set('val','11');titlefont=appendstyle('fonts',strong)
 pairfill=createfill('F5F7F9');pairborder=createborder(['bottom'],'DAE0E5');tableborder=createborder(['left','right','top','bottom'],'C8CFD5')
 fmt=sty.find(q('numFmts'));ids=[int(j.get('numFmtId')) for j in fmt];timefmt=max(ids+[163])+1;child(fmt,'numFmt',numFmtId=timefmt,formatCode='hh:mm');fmt.set('count',str(len(fmt)))
 styles={'title':createxf(font=titlefont,fill=13),'section':89,'caption':createxf(font=15),'text':87,'pairlabel':createxf(font=15,fill=pairfill,border=pairborder),'pairtext':createxf(border=pairborder),'tableHeader':createxf(font=15,fill=13,border=tableborder,align='center'),'tabletext':createxf(border=tableborder,align='center'),'tabletime':createxf(border=tableborder,align='center',numfmt=timefmt),'tablenum':createxf(border=tableborder,align='center',numfmt=1)}
 strings={''.join(i.itertext()):k for k,i in enumerate(sst)}
 count=int(sst.get('count'))
 def ref(text):
  global count
  count+=1
  if text not in strings:
   strings[text]=len(sst);i=child(sst,'si');t=child(i,'t');t.text=text
  return strings[text]
 def rm(old):
  global count
  if old is not None and old.get('t')=='s':count-=1
 def newcell(addr,style,value=None,numeric=False):
  a=el('c',r=addr,s=style)
  if value is not None:
   if numeric: child(a,'v').text=str(value)
   else:a.set('t','s');child(a,'v').text=str(ref(value))
  return a
 for addr,value in doc['top'].items():
  old=cells[addr];rm(old);new=newcell(addr,old.get('s'),value);old.getparent().replace(old,new)
 for m in list(merges):
  addr=m.get('ref');row=int(re.search(r'\d+',addr).group())
  if colnum(addr)>=5 and row>=14:merges.remove(m)
 tall={25:46.5,30:33,31:33,32:33,42:33,43:33,45:33,46:33,47:33,49:33,50:33,53:33,54:33}
 for r in doc['rows']:
  n=r['row'];kind=r['kind'];row=rows.get(n)
  if row is None:
   row=child(sd,'row',r=n,spans='5:11',ht=tall.get(n,22.5),customHeight=1)
  elif n>15:row.set('ht',str(tall.get(n,22.5)));row.set('customHeight','1')
  for old in list(row):
   if old.tag==q('c') and 5<=colnum(old.get('r'))<=11:rm(old);row.remove(old)
  if kind=='pair':
   child(merges,'mergeCell',ref=f'F{n}:K{n}')
   for c in 'EFGHIJK':row.append(newcell(c+str(n),styles['pairlabel' if c=='E' else 'pairtext'],r['label'] if c=='E' else r['text'] if c=='F' else None))
  elif kind in ['tableHeader','table']:
   for c,value in zip('EFGHIJK',r['values']):
    if kind=='tableHeader':style=styles[kind];numeric=False
    elif c in 'FGHI':
     style=styles['tabletime'];h,m=map(int,value.split(':'));value=(h*60+m)/1440;numeric=True
    elif c in 'JK':style=styles['tablenum'];value=int(value);numeric=True
    else:style=styles['tabletext'];numeric=False
    row.append(newcell(c+str(n),style,value,numeric))
  else:
   child(merges,'mergeCell',ref=f'E{n}:K{n}')
   for c in 'EFGHIJK':row.append(newcell(c+str(n),styles[kind],r['text'] if c=='E' else None))
 merges.set('count',str(len(merges)));sheets.find(q('dimension')).set('ref','A1:K54')
 sst.set('count',str(count));sst.set('uniqueCount',str(len(sst)))
 parts={'xl/worksheets/sheet1.xml':xml(sheets),'xl/styles.xml':xml(sty),'xl/sharedStrings.xml':xml(sst)}
 with ZipFile(out,'w') as zz:
  for item in z.infolist():zz.writestr(item,parts.get(item.filename,z.read(item.filename)))
print('PACKAGE_BUILD',out)
