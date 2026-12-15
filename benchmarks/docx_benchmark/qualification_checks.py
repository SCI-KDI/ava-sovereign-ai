"""Output-only qualification checks: no engine import, plan, operation or log dependency."""
from docx import Document
from pathlib import Path
from zipfile import ZipFile
from lxml import etree as E
from collections import Counter
import re
W='http://schemas.openxmlformats.org/wordprocessingml/2006/main'
NS={'w':W}
Q=lambda n:f'{{{W}}}{n}'
def xp(e,s):return e.xpath(s,namespaces=NS)
def text(e,reject=False):
 expr='.//w:t[not(ancestor::w:ins or ancestor::w:moveTo)]/text() | .//w:delText[not(ancestor::w:ins or ancestor::w:moveTo)]/text()' if reject else './/w:t[not(ancestor::w:del or ancestor::w:moveFrom)]/text()'
 return ''.join(xp(e,expr))
def doc(path):
 with ZipFile(path) as z:return {n:E.fromstring(z.read(n),parser=E.XMLParser(resolve_entities=False,no_network=True)) for n in z.namelist() if n.endswith(('.xml','.rels'))}
def body(x):return xp(x['word/document.xml'],'/w:document/w:body')[0]
def blocks(x,reject=False):
 out=[]
 for b in body(x):
  if b.tag==Q('p'):
   t=text(b,reject)
   if t:out.append(('p',t))
  elif b.tag==Q('tbl'):
   out.append(('t',tuple(tuple(text(c,reject) for c in xp(r,'./w:tc')) for r in xp(b,'./w:tr'))))
  elif b.tag!=Q('sectPr'):out.append(('other',(E.QName(b).localname,text(b,reject))))
 return out
def tables(x):return [v for k,v in blocks(x) if k=='t']
def furniture(x):
 return {kind:Counter((text(e),tuple(xp(e,'//w:fldSimple/@w:instr | //w:instrText/text()'))) for n,e in x.items() if re.fullmatch(fr'word/{kind}\d+\.xml',n)) for kind in ('header','footer')}
def same_furniture(a,b):return furniture(a)==furniture(b)
def starts(x):
 """Explicit page boundary before each fiche: pageBreakBefore or preceding page break/section. No engine-specific representation."""
 ps=list(body(x));result=[];pending=False
 for b in ps:
  if b.tag!=Q('p'):continue
  t=text(b); direct=xp(b,'./w:pPr/w:pageBreakBefore');pb=bool(direct and direct[0].get(Q('val'),'true') not in ('0','false','off'))
  if not direct:
   styles=x.get('word/styles.xml'); sid=xp(b,'./w:pPr/w:pStyle/@w:val'); seen=set()
   while styles is not None and sid and sid[0] not in seen:
    seen.add(sid[0]); st=next((e for e in styles if e.get(Q('styleId'))==sid[0]),None)
    if st is None:break
    prop=xp(st,'./w:pPr/w:pageBreakBefore')
    if prop:
     pb=prop[0].get(Q('val'),'true') not in ('0','false','off');break
    sid=xp(st,'./w:basedOn/@w:val')
  if re.match(r'^Fiche \d\d — ',t):result.append((t[:8],bool(pb or pending)))
  if t:pending=False
  if xp(b,'.//w:br[@w:type="page"] | ./w:pPr/w:sectPr[not(w:type/@w:val="continuous")]'):pending=True
 return result
def style_signature(p,run=None):
 def inherited(attr):
  fonts=[]
  if run is not None:fonts.append(run.font);s=run.style;seen=set()
  else:s=None;seen=set()
  while s and s.style_id not in seen:
   seen.add(s.style_id);fonts.append(s.font);s=s.base_style
  s=p.style;seen=set()
  while s and s.style_id not in seen:
   seen.add(s.style_id);fonts.append(s.font);s=s.base_style
  for f in fonts:
   val=f.color.rgb if attr=='color' else getattr(f,attr)
   if val is not None:return str(val) if attr=='color' else (round(val.pt,2) if attr=='size' else val)
  return None
 return tuple(inherited(k) for k in ('name','size','color','bold'))
def has_style(p,expected):
 rs=[r for r in p.runs if r.text.strip()]
 return bool(rs) and all(style_signature(p,r)==expected for r in rs)
def check_styles(pred,mode):
 d=Document(pred);ps=[p for p in d.paragraphs if p.text.strip()]
 title=('Liberation Serif',26.0,'703D19',True);heading=('Liberation Serif',17.0,'703D19',True);normal=('Liberation Serif',12.0,'303030',False)
 if mode=='transfer':
  a=[p for p in ps if p.text=='Dossier de suivi des services 2026'];h=[p for p in ps if re.match(r'^Fiche \d\d — ',p.text)];other=[p for p in ps if p not in a+h and p.text!='Dossier de suivi des services 2026' and not re.match(r'^Fiche \d\d — ',p.text)]
  return len(a)==1 and has_style(a[0],title) and len(h)==12 and all(has_style(p,heading) for p in h) and bool(other) and all(has_style(p,normal) for p in other)
 a=[p for p in ps if p.text=='Synthèse de contrôle'];return len(a)==1 and has_style(a[0],title)
def qualify(cid,fixtures,pred):
 if not cid.startswith('QUAL-'):return []
 n=int(cid.split('-')[1]);a=doc(fixtures/('qual_formulaire.docx' if n==5 else 'qual_dossier.docx'));b=doc(pred);actual=blocks(b);original=blocks(a);checks={}
 if n==1:
  expected=[(k,v.replace('Délai applicable : 15 jours ouvrables.','Délai applicable : 20 jours ouvrables.') if k=='p' else v) for k,v in original]
  checks={'exact accepted content and tables':actual==expected,'reject restores full content and tables':blocks(b,True)==original,'native new revisions':bool(xp(body(b),'.//w:ins')) and bool(xp(body(b),'.//w:del')),'same page boundaries':starts(a)==starts(b),'same header/footer and fields':same_furniture(a,b)}
 elif n==2:
  expected=[];i=0
  for k,v in original:
   if k=='t':
    i+=1
    if i==7:v=tuple(row+(('Remarques' if j==0 else 'À confirmer' if j==1 else ''),) for j,row in enumerate(v))
   expected.append((k,v))
  checks={'exact all blocks and all table cells':actual==expected,'same page boundaries':starts(a)==starts(b),'same header/footer and fields':same_furniture(a,b)}
 elif n==3:
  checks={'exact source body and tables':actual==original,'same page boundaries':starts(a)==starts(b),'target header/footer and fields':same_furniture(doc(fixtures/'qual_charte.docx'),b),'target typography (effective run/style cascade)':check_styles(pred,'transfer')}
 elif n==4:
  first=next(i for i,(k,v) in enumerate(original) if k=='p' and v.startswith('Fiche 01 — '));last=next(i for i,(k,v) in enumerate(original) if k=='p' and v.startswith('Fiche 12 — '));expected=original[:first]+original[last:]+original[first:last]
  boundaries=starts(b);checks={'exact full reordered blocks':actual==expected,'all subsequent fiches start on new page':len(boundaries)==12 and not boundaries[0][1] and all(flag for _,flag in boundaries[1:]),'same header/footer and fields':same_furniture(a,b)}
 elif n==5:
  vals={'[RÉFÉRENCE]':'D-204','[COMMUNE]':'Val-des-Prés','[DATE]':'18 mai 2026','[OBJET]':'Révision des horaires','[CONTACT]':'Léa Exemple'}
  expected=[(k,tuple(tuple(vals.get(c,c) for c in row) for row in v) if k=='t' else v) for k,v in original]
  checks={'exact filled cells and reserved content':actual==expected,'same header/footer and fields':same_furniture(a,b)}
 elif n==6:
  expected=(('Fiche','Dossiers reçus','Dossiers clos'),('03','101','75'),('09','143','105'))
  ts=tables(b);norm=lambda s: (re.match(r'^(?:Fiche\s+)?0*(\d+)(?:\s*[-–—].*)?$',s.strip(),re.I).group(1) if re.match(r'^(?:Fiche\s+)?0*(\d+)(?:\s*[-–—].*)?$',s.strip(),re.I) else s.strip())
  ok=len(ts)==1 and len(ts[0])==3 and all(len(r)==3 for r in ts[0]) and ts[0][0]==expected[0] and { (norm(r[0]),r[1].strip(),r[2].strip()) for r in ts[0][1:]}=={(norm(r[0]),r[1],r[2]) for r in expected[1:]}
  txt='\n'.join(v for k,v in actual if k=='p');checks={'exact two source data rows':ok,'title and comparison paragraph':any(k=='p' and v=='Synthèse de contrôle' for k,v in actual) and len([v for k,v in actual if k=='p' and v!='Synthèse de contrôle'])>=1,'no example text':not any(t in txt for t in ('Exemple de titre','Exemple de rubrique','Texte témoin')),'target header/footer and fields':same_furniture(doc(fixtures/'qual_charte.docx'),b),'target title typography':check_styles(pred,'new')}
 else:raise ValueError('unknown qualification task '+cid)
 return [{'check':'qualification: '+k,'ok':bool(v)} for k,v in checks.items()]
