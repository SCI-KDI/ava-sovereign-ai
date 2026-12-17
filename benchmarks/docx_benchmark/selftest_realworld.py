"""CPU-only evaluator qualification using independent fixture mutations, not AVA."""
from pathlib import Path
from tempfile import TemporaryDirectory
from zipfile import ZipFile
from copy import deepcopy
from lxml import etree as E
import json
from realworld_checks import *
from generate_realworld import PROSE
ROOT=Path(__file__).resolve().parent;F=ROOT/'fixtures';T=F/'rw_cadrage.docx'

def set_text(p,value):
 # Reference writer deliberately edits XML directly, independently of the tested solver.
 for child in list(p):
  if child.tag!=q('pPr'):p.remove(child)
 r=E.SubElement(p,q('r'))
 for i,line in enumerate(value.split('\n')):
  if i:E.SubElement(r,q('br'))
  t=E.SubElement(r,q('t'));t.text=line;t.set('{http://www.w3.org/XML/1998/namespace}space','preserve')
def set_cell(c,v,keep=False):
 if keep and c.xpath('.//w:sdt',namespaces=NS):
  t=c.xpath('.//w:sdtContent//w:t',namespaces=NS)[0];t.text=v
  for date in c.xpath('.//w:date',namespaces=NS):date.set(q('fullDate'),'2028-03-18T00:00:00Z')
 else:
  p=c.find(q('p'));set_text(p,v)
  for extra in c.findall(q('p'))[1:]:c.remove(extra)
def write(root,p):
 with ZipFile(T) as zin,ZipFile(p,'w') as zout:
  for n in zin.namelist():zout.writestr(n,E.tostring(root,encoding='UTF-8',xml_declaration=True,standalone=True) if n=='word/document.xml' else zin.read(n))
def checked(e,v):
 for n in e.xpath('.//w14:checked',namespaces=NS):n.set('{'+W14+'}val','1' if v else '0')
 for n in e.xpath('.//w:sdtContent//w:t',namespaces=NS):n.text='☒' if v else '☐'
def ref(row,p,wrong=False):
 req=row['requirements'];d=load(T);r=d['word/document.xml'];ts=tables(d);seg=segments(d)
 for i,v in req.get('tables',{}).items():
  i=int(i);t=ts[i]
  while len(t.findall(q('tr')))<len(v)+1:t.append(deepcopy(t.findall(q('tr'))[-1]))
  off=1 if i in (0,2,5,7) else 0
  for j,vs in enumerate(v,1):
   for k,val in enumerate(vs,off):set_cell(t.findall(q('tr'))[j].findall(q('tc'))[k],val,keep=i==0)
 for i,vals in req.get('matrices',{}).items():
  t=ts[int(i)];cols=matrix(t)[0][1:]
  for j,v in enumerate(vals,1):
   for c,label in zip(t.findall(q('tr'))[j].findall(q('tc'))[1:],cols):checked(c,label==v)
 for s,vals in req.get('choices',{}).items():
  for e in seg[s]:
   if e.tag!=q('p'):continue
   for sd in e.xpath('.//w:sdt[w:sdtPr/w14:checkbox]',namespaces=NS):
    alias=sd.xpath('./w:sdtPr/w:alias/@w:val',namespaces=NS)[0];alias=re.sub(r'^(Impact|Priorité|Décision|Résultat) ','',alias);checked(sd,alias in vals)
 for s,vals in req.get('lines',{}).items():
  for label,v in vals.items():
   pp=[e for e in seg[s] if e.tag==q('p') and text(e).startswith(label)];assert len(pp)==1,(s,label,pp);set_text(pp[0],label+' '+v)
 for s,ex in req.get('prose',{}).items():
  pp=[e for e in seg[s] if e.tag==q('p') and text(e).strip()];assert len(pp)==1,(s,pp);p0=pp[0]
  vals=ex.get('exact_paragraphs') or [PROSE[s]];set_text(p0,vals[0])
  for val in vals[1:]:
   p1=deepcopy(p0);set_text(p1,val);p0.addnext(p1);p0=p1
 if wrong:
  # Different defect classes: corrupt a requested value/selection or the target document's title.
  if row['id']=='RW-003':checked(ts[3].findall(q('tr'))[1].findall(q('tc'))[1],True)
  elif row['id']=='RW-004':set_cell(ts[6].findall(q('tr'))[1].findall(q('tc'))[3],'Verrouiller les créneaux. Informer les agents.')
  elif row['id']=='RW-002':set_cell(ts[0].findall(q('tr'))[1].findall(q('tc'))[1],'Publique',keep=True)
  else:set_cell(ts[2].findall(q('tr'))[1].findall(q('tc'))[1],'BR-999')
 write(r,p)
def main():
 rows=json.loads((ROOT/'realworld_tasks.json').read_text());ok=0
 with TemporaryDirectory() as tmp:
  for row in rows:
   p=Path(tmp)/(row['id']+'.docx');ref(row,p);checks=qualify(row,F,p);fail=[c['check'] for c in checks if not c['ok']]
   assert not fail,(row['id'],fail)
   assert any(not c['ok'] for c in qualify(row,F,T)),row['id']+' unchanged false positive'
   ref(row,p,True);assert any(not c['ok'] for c in qualify(row,F,p)),row['id']+' mutated false positive'
   ok+=1;print(row['id'],len(checks),'checks: reference OK, no-op and mutation rejected')
 print(f'{ok}/{len(rows)} evaluator self-tests passed (CPU)')
if __name__=='__main__':main()
