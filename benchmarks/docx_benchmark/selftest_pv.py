"""CPU-only evaluator qualification; fixture mutations independent of the solver."""
from pathlib import Path
from tempfile import TemporaryDirectory
from copy import deepcopy
from docx import Document
from docx.oxml.ns import qn
import json
from pv_checks import qualify
ROOT=Path(__file__).resolve().parent;F=ROOT/'fixtures'

def reference(row,path):
 req=row['requirements'];d=Document(F/row['inputs'][0]);ps=d.paragraphs
 if 'subtitle' in req:next(p for p in ps if p.style.name=='Subtitle').text=req['subtitle']
 for key,value in req.get('cover',{}).items():
  p=next(p for p in ps if p.text.startswith(key+' :'));p.text=key+' :\t'+value
 for label,key in [('Participants','participants'),('Absents','absents')]:
  if key not in req:continue
  ps=d.paragraphs;p=ps[next(i for i,p in enumerate(ps) if p.text==label+' :')+1];p.text=req[key][0]
  for value in req[key][1:]:
   e=deepcopy(p._p);p._p.addnext(e);from docx.text.paragraph import Paragraph;p=Paragraph(e,d._body);p.text=value
 if req.get('dynamic_agenda'):
  ps=d.paragraphs;h=next(p for p in ps if p.text=='Point à l’ordre du jour 1');end=next(p for p in ps if p.text=='Point à l’ordre du jour n');h.text='Périmètre du pilote';end.text='Architecture et sécurité';p=ps[ps.index(end)+1] if end in ps else next(p for i,p in enumerate(ps) if i and ps[i-1].text=='Architecture et sécurité')
  for label in ['Calendrier et utilisateurs','Budget','Risques et suivi']:
   e=deepcopy(end._p);p._p.addnext(e);from docx.text.paragraph import Paragraph;h=Paragraph(e,d._body);h.text=label;e=deepcopy(p._p);h._p.addnext(e);p=Paragraph(e,d._body)
 for i,rows in req.get('tables',{}).items():
  t=d.tables[int(i)]
  for j,rowval in enumerate(rows,1):
   for c,v in zip(t.rows[j].cells,rowval):c.text=v
 heads=[p for p in d.paragraphs if p.style.name=='Heading 1']
 for key,lines in req.get('sections',{}).items():
  idx=int(key);h=heads[idx];ps=d.paragraphs;start=next(i for i,p in enumerate(ps) if p._p is h._p)+1
  if idx==8:
   for p,v in zip(ps[start:start+4],lines):p.text=v
  else:
   p=ps[start];p.text=lines[0]
   for v in lines[1:]:
    e=deepcopy(p._p);p._p.addnext(e);from docx.text.paragraph import Paragraph;p=Paragraph(e,d._body);p.text=v
 d.save(path)

def main():
 rows=json.loads((ROOT/'pv_tasks.json').read_text(encoding='utf8'))
 with TemporaryDirectory() as tmp:
  p=Path(tmp)/'pred.docx'
  for row in rows:
   reference(row,p);checks=qualify(row,F,p);bad=[c for c in checks if not c['ok']];assert not bad,(row['id'],bad)
   assert any(not c['ok'] for c in qualify(row,F,F/row['inputs'][0])),row['id']+' unchanged accepted'
   d=Document(p);d.tables[-1].cell(1,5).text='01.01.2030';d.save(p);assert any(not c['ok'] for c in qualify(row,F,p)),row['id']+' invented closure accepted'
   print(row['id'],len(checks),'checks: reference OK; unchanged and invented closure rejected')
 print(f'{len(rows)}/{len(rows)} PV evaluator self-tests passed (CPU)')
if __name__=='__main__':main()
