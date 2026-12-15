"""CPU-only reference and mutation checks. No engine, network or LLM calls."""
from copy import deepcopy
from pathlib import Path
from tempfile import TemporaryDirectory
from docx import Document
from docx.shared import Cm
from docx.oxml import OxmlElement
from docx.oxml.ns import qn
import benchmark as b
from qualification_checks import qualify
F=Path(__file__).resolve().parent/'fixtures'

def reference(n):
 d=Document(F/('qual_formulaire.docx' if n==5 else 'qual_charte.docx' if n in (3,6) else 'qual_dossier.docx'))
 if n==1:
  for i,p in enumerate(d.paragraphs):
   if p.text!='Délai applicable : 15 jours ouvrables.':continue
   p.clear();p.add_run('Délai applicable : ')
   for j,(tag,t) in enumerate((('del','15'),('ins','20'))):
    rev=OxmlElement('w:'+tag);rev.set(qn('w:id'),str(i*2+j));rev.set(qn('w:author'),'Test synthétique');rev.set(qn('w:date'),'2026-01-01T00:00:00Z');r=OxmlElement('w:r');v=OxmlElement('w:delText' if tag=='del' else 'w:t');v.text=t;r.append(v);rev.append(r);p._p.append(rev)
   p.add_run(' jours ouvrables.')
  d.settings.element.append(OxmlElement('w:trackRevisions'))
 elif n==2:
  t=d.tables[6];c=t.add_column(Cm(3));c.cells[0].text='Remarques';c.cells[1].text='À confirmer'
 elif n==3:
  src=Document(F/'qual_dossier.docx');body=d._element.body
  for child in list(body):
   if child.tag!=qn('w:sectPr'):body.remove(child)
  for child in src._element.body:
   if child.tag==qn('w:sectPr'):continue
   el=deepcopy(child)
   if el.tag==qn('w:p'):
    pp=el.find(qn('w:pPr'));st=pp.find(qn('w:pStyle')) if pp is not None else None
    if st is not None:
     names={src.styles[k].style_id:d.styles[v].style_id for k,v in [('Dossier - titre','Charte / titre'),('Fiche - titre','Charte / rubrique'),('Fiche - corps','Charte / texte')]}
     st.set(qn('w:val'),names.get(st.get(qn('w:val')),st.get(qn('w:val'))))
   body.insert(len(body)-1,el)
 elif n==4:
  body=d._element.body;ps=d.paragraphs;first=next(p for p in ps if p.text.startswith('Fiche 01 —'));last=next(p for p in ps if p.text.startswith('Fiche 12 —'));first.paragraph_format.page_break_before=True;last.paragraph_format.page_break_before=False
  elems=list(body);start=elems.index(last._p);move=elems[start:-1]
  for elem in move:first._p.addprevious(elem)
 elif n==5:
  for j,v in enumerate(('D-204','Val-des-Prés','18 mai 2026','Révision des horaires','Léa Exemple'),1):d.tables[0].cell(j,1).text=v
 elif n==6:
  body=d._element.body
  for child in list(body):
   if child.tag!=qn('w:sectPr'):body.remove(child)
  d.add_paragraph('Synthèse de contrôle',style='Charte / titre');t=d.add_table(rows=3,cols=3);t.style='Table Grid'
  for row,vals in zip(t.rows,[('Fiche','Dossiers reçus','Dossiers clos'),('03','101','75'),('09','143','105')]):
   for c,v in zip(row.cells,vals):c.text=v
  d.add_paragraph('La fiche 09 présente davantage de dossiers reçus et clos que la fiche 03.',style='Charte / texte')
 return d

def mutate(d,n):
 if n==1:
  p=next(p for p in d.paragraphs if p.text.startswith('Rappel historique'));p.text=p.text.replace('15','20')
 if n==2:d.tables[6].cell(1,2).text='0'
 if n==3:d.paragraphs[0].style='Normal'
 if n==4:d.paragraphs[-1].text='Référence erronée'
 if n==5:d.tables[1].cell(1,0).text='Accepté'
 if n==6:d.tables[0].cell(2,2).text='999'

def main():
 rows=[r for r in b.cases(True,True,True) if r['id'].startswith('QUAL-')]
 with TemporaryDirectory() as tmp:
  p=Path(tmp);preds=p/'preds';preds.mkdir()
  for n,r in enumerate(rows,1):
   folder=preds/r['id'];folder.mkdir();f=folder/'pred.docx';d=reference(n);d.save(f)
   good=qualify(r['id'],F,f);assert all(c['ok'] for c in good),(r['id'],good)
   report=b.evaluate([r],F,preds,None);assert report['cases'][0]['status']=='NEEDS_REVIEW',report
   mutate(d,n);d.save(f);bad=qualify(r['id'],F,f);assert not all(c['ok'] for c in bad),(r['id'],bad)
   unchanged=F/('qual_formulaire.docx' if n==5 else 'qual_charte.docx' if n==6 else 'qual_dossier.docx');noop=qualify(r['id'],F,unchanged);assert not all(c['ok'] for c in noop),(r['id'],noop)
   print(r['id'],'reference OK; targeted mutation detected; unchanged input detected')
 print('6 references + 12 negative controls passed; no inference.')
if __name__=='__main__':main()
