"""Outcome-only checks for the synthetic minutes family; no AVA imports."""
import re
from realworld_checks import load,body,tables,matrix,style,text,q,NS,norm,furniture

def txt(p):
 return ''.join((' ' if x.tag==q('tab') else '\n' if x.tag==q('br') else x.text or '') for x in p.xpath('.//w:t[not(ancestor::w:del or ancestor::w:moveFrom)] | .//w:br[not(ancestor::w:del or ancestor::w:moveFrom)] | .//w:tab[not(ancestor::w:del or ancestor::w:moveFrom)]',namespaces=NS))
def ishead(p):return p.tag==q('p') and style(p).lower().startswith('heading')
def split(d):
 seg={'cover':[]}; names=[];key='cover'
 for e in body(d):
  if ishead(e):
   key=txt(e);names.append((key,style(e),e));seg.setdefault(key,[])
  elif e.tag in (q('p'),q('tbl')):seg[key].append(e)
 return names,seg

def sig(es):
 return [(e.tag,style(e),txt(e)) if e.tag==q('p') else (e.tag,matrix(e)) for e in es]
def nonempty(es):return [txt(e) for e in es if e.tag==q('p') and txt(e).strip()]
def values(es):return [norm(x) for x in nonempty(es)]
def heading_numbered(p,d):
 # Native numbering can be direct or inherited from a paragraph style.
 n=p.find(q('pPr')); n=n.find(q('numPr')) if n is not None else None
 if n is None:
  for st in d['word/styles.xml'].xpath('./w:style[@w:styleId=$s]',namespaces=NS,s=style(p)):
   n=st.find('./'+q('pPr')+'/'+q('numPr'))
   if n is not None:break
 if n is None:return False
 nid=n.find(q('numId'))
 return nid is not None and nid.get(q('val')) not in (None,'0') and bool(d.get('word/numbering.xml').xpath('./w:num[@w:numId=$id]',namespaces=NS,id=nid.get(q('val'))))
def setup(d):
 return [tuple((x.tag,tuple(sorted(x.attrib.items()))) for x in p if x.tag in (q('pgSz'),q('pgMar'),q('type'))) for p in body(d).xpath('.//w:sectPr',namespaces=NS)]
def section_name(n):return re.sub(r'^\d+(?:\.\d+)*\.?\s+','',n)
def qualify(row,fixtures,pred):
 req=row['requirements'];a=load(fixtures/row['inputs'][0]);b=load(pred);ha,sa=split(a);hb,sb=split(b);out=[]
 def add(label,ok):out.append({'check':'realworld PV: '+label,'ok':bool(ok)})
 # Use template headings as the structural contract, except explicit agenda expansion.
 expected=[(n,s) for n,s,_ in ha]
 if req.get('dynamic_agenda'):
  ix=next(i for i,(n,s) in enumerate(expected) if n=='Point à l’ordre du jour 1');expected[ix:ix+2]=[(n,'Heading1') for n in ['Périmètre du pilote','Architecture et sécurité','Calendrier et utilisateurs','Budget','Risques et suivi']]
 add('headings and hierarchy',[(n,s) for n,s,_ in hb]==expected)
 add('native numbering on all headings',all(heading_numbered(p,b) for _,_,p in hb))
 add('header/footer and pagination fields',furniture(a)==furniture(b))
 add('portrait/landscape geometry and section count',setup(a)==setup(b))
 ta,tb=tables(a),tables(b);add('five native tables',len(ta)==len(tb)==5)
 add('table placement',[(k,len([e for e in es if e.tag==q('tbl')])) for k,es in sa.items() if any(e.tag==q('tbl') for e in es)]==[(k,len([e for e in es if e.tag==q('tbl')])) for k,es in sb.items() if any(e.tag==q('tbl') for e in es)])
 if len(tb)==5:
  for i,(x,y) in enumerate(zip(ta,tb)):
   mx,my=matrix(x),matrix(y);target=req.get('tables',{}).get(str(i));want=[r[:] for r in mx]
   if target is not None:want[1:1+len(target)]=target
   add(f'table {i+1}: row/column counts',len(my)==len(want) and all(len(r)==len(want[0]) for r in my))
   for j,r in enumerate(want):
    add(f'table {i+1} row {j}: all values and untouched cells',j<len(my) and list(map(norm,my[j]))==list(map(norm,r)))
 # Cover: check labels and all values; no additions outside the requested fields.
 def cover_parts(es):
  lines=nonempty(es);d={};people={'Participants':[],'Absents':[]};group=None;extra=[]
  for l in lines:
   if norm(l) in ('participants :','absents :'):
    group=l.split(':')[0].strip();continue
   if group:people[group].append(l);continue
   if ':' in l:k,v=l.split(':',1);d[k.strip()]=v.strip()
   else:extra.append(l)
  return d,people,extra
 ca,pa,ea=cover_parts(sa['cover']);cb,pb,eb=cover_parts(sb['cover']);want={**ca,**req.get('cover',{})}
 add('cover labels and values',set(cb)==set(want) and all(norm(cb[k])==norm(v) for k,v in want.items()))
 if 'subtitle' in req:ea=[ea[0],req['subtitle']]
 add('cover title and subtitle',list(map(norm,ea))==list(map(norm,eb)))
 for label,key in [('Participants','participants'),('Absents','absents')]:
  want=req.get(key,pa[label]);add(label+' exact membership and separate entries',sorted(map(norm,pb[label]))==sorted(map(norm,want)))
 # One decision per paragraph, preserve non-target sections. Narrative exact wording is not required;
 # explicitly stated factual anchors are checked locally, with semantic review still pending.
 main=[n for n,s in expected if s=='Heading1'];sections=req.get('sections',{})
 anchors={
 '1':['22.04.2031','huit','six','réserve'],
 '2':['prêt','restitution','réservations externes','report'],
 '3':['compte interne','sécurité','protection des données','condition'],
 '4':['23.06.2031','10','confirm'] if row['id']=='RW-020' else ['16.06.2031','12','confirm'],
 '5':['96000','14000','test','supplémentaire'],
 '6':['30','90','maintenance','non arbitr'],
 }
 def numeric_norm(x):return re.sub(r'(?<=\d)[\s\'’](?=\d)','',norm(x))
 for idx,n in enumerate(main):
  if str(idx) in sections:
   want=sections[str(idx)];got=nonempty(sb.get(n,[]))
   if idx in (7,8):
    add(n+': expected entries',sorted(map(norm,got))==sorted(map(norm,want)))
    if idx==7:
     ps=[p for p in sb.get(n,[]) if p.tag==q('p') and txt(p).strip()];add('decisions are native list paragraphs',all(style(p).lower().startswith('listbullet') or p.find('./'+q('pPr')+'/'+q('numPr')) is not None for p in ps))
   else:
    joined=numeric_norm(' '.join(got));add(n+': required factual anchors',all(numeric_norm(t) in joined for t in anchors[str(idx)]))
    add(n+': no unfilled placeholder','a renseigner' not in joined)
  elif n in sa and n not in [k for k,es in sa.items() if any(e.tag==q('tbl') for e in es)]:add(n+': unchanged',sig(sa[n])==sig(sb.get(n,[])))
 for n,s,_ in ha:
  if s!='Heading1' and n in sa:
   add(n+': non-table content preserved',sig([e for e in sa[n] if e.tag!=q('tbl')])==sig([e for e in sb.get(n,[]) if e.tag!=q('tbl')]))
 return out
