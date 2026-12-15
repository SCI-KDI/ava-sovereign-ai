"""Supplemental output-based checks for the 14 legacy tasks that accepted an unchanged input.
No AVA dependency. A passing result is still not a complete review.
"""
from docx import Document
from docx.enum.text import WD_ALIGN_PARAGRAPH
from qualification_checks import doc,blocks,body,text,xp,Q,same_furniture
from zipfile import ZipFile
from pathlib import Path
import hashlib,posixpath,re
from collections import Counter
IDS={6,9,10,23,24,26,33,36,37,50,72,78,93,100}

def fonts(p,r):
 yield r.font
 for s in (r.style,p.style):
  seen=set()
  while s and s.style_id not in seen:
   seen.add(s.style_id);yield s.font;s=s.base_style

def fontprop(p,r,key):
 for f in fonts(p,r):
  v=f.color.rgb if key=='color' else getattr(f,key)
  if v is not None:return str(v) if key=='color' else v
 return False if key in ('bold','italic','strike','subscript','superscript') else None

def chars(p,key):return [(c,fontprop(p,r,key)) for r in p.runs for c in r.text]
def prop(p,key):
 v=getattr(p.paragraph_format,key)
 if v is not None:return v
 s=p.style;seen=set()
 while s and s.style_id not in seen:
  seen.add(s.style_id);v=getattr(s.paragraph_format,key)
  if v is not None:return v
  s=s.base_style
 return None

def target_fmt(a,b,indices,key,value,span=None):
 if len(a.paragraphs)!=len(b.paragraphs):return False
 for i,(p,q) in enumerate(zip(a.paragraphs,b.paragraphs)):
  before=chars(p,key);after=chars(q,key)
  if len(before)!=len(after):return False
  if i in indices:
   mask=range(len(before)) if span is None else span
   expected=[(c,value if j in mask else v) for j,(c,v) in enumerate(before)]
  else:expected=before
  if after!=expected:return False
 return True

def images(path,x):
 rel={e.get('Id'):e.get('Target') for e in x.get('word/_rels/document.xml.rels',[])};result=[]
 with ZipFile(path) as z:
  for d in xp(body(x),'.//w:drawing'):
   ex=d.xpath('.//*[local-name()="extent" and namespace-uri()="http://schemas.openxmlformats.org/drawingml/2006/wordprocessingDrawing"]'); refs=d.xpath('.//*[local-name()="blip"]/@*[local-name()="embed"]');
   if not ex or not refs or refs[0] not in rel:continue
   target=rel[refs[0]];n=target.lstrip('/') if target.startswith('/') else posixpath.normpath(posixpath.join('word',target));result.append((int(ex[0].get('cx')),int(ex[0].get('cy')),hashlib.sha256(z.read(n)).hexdigest()))
 return result

def subseq_with_additions(original,pred):
 i=0;add=[]
 for j,v in enumerate(pred):
  if i<len(original) and v==original[i]:i+=1
  else:add.append((j,v))
 return i==len(original),add

def legacy_checks(row,fixtures,pred):
 if not row['id'].startswith('AVA-'):return []
 n=int(row['id'].split('-')[1])
 if n not in IDS:return []
 src=fixtures/row['inputs'][0];ax=doc(src);bx=doc(pred);ab=blocks(ax);bb=blocks(bx);a=Document(src);b=Document(pred);checks={}
 if n in (6,9,10,23,24,33,36,37,50,72):checks['body text and table data unchanged']=ab==bb;checks['header/footer text and fields unchanged']=same_furniture(ax,bx)
 if n==6:checks['title only green']=target_fmt(a,b,{0},'color','008000')
 elif n==9:
  i=next(i for i,p in enumerate(a.paragraphs) if 'biodiversité' in p.text);start=a.paragraphs[i].text.index('biodiversité');checks['only the requested word becomes italic']=target_fmt(a,b,{i},'italic',True,range(start,start+len('biodiversité')))
 elif n==10:
  checks['strikethrough removed from last paragraph only']=target_fmt(a,b,{len(a.paragraphs)-1},'strike',False)
  for key in ('subscript','superscript'):checks[key+' preserved']=all(chars(p,key)==chars(q,key) for p,q in zip(a.paragraphs,b.paragraphs)) and len(a.paragraphs)==len(b.paragraphs)
 elif n==23:
  idx={i for i,p in enumerate(a.paragraphs) if p.style.name=='Heading 1'};checks['only level-one titles blue']=target_fmt(a,b,idx,'color','0000FF');checks['only level-one titles bold']=target_fmt(a,b,idx,'bold',True)
 elif n==24:
  checks['title centered']=bool(b.paragraphs) and prop(b.paragraphs[0],'alignment')==WD_ALIGN_PARAGRAPH.CENTER
  v=prop(b.paragraphs[0],'space_after') if b.paragraphs else None;checks['title spacing after 18 pt']=v is not None and abs(v.pt-18)<0.05
  checks['other paragraph alignments and spacing unchanged']=len(a.paragraphs)==len(b.paragraphs) and all(prop(p,k)==prop(q,k) for p,q in zip(a.paragraphs[1:],b.paragraphs[1:]) for k in ('alignment','space_after'))
 elif n==26:
  v=next(v for v in ab if v[0]=='p' and 'entre en vigueur' in v[1]);expected=ab.copy();expected.remove(v);expected.insert(1,v);checks['complete body in expected order']=bb==expected;checks['header/footer unchanged']=same_furniture(ax,bx)
 elif n==33:
  cells=b.tables[0].rows[-1].cells if b.tables else [];checks['last table row bold']=len(cells)==3 and all(all(fontprop(p,r,'bold') for p in c.paragraphs for r in p.runs if r.text) for c in cells)
  # Direct or inherited shading can be equivalent; leave uncertain inheritance for manual review.
  fills=[c._tc.xpath('./w:tcPr/w:shd/@w:fill') for c in cells];checks['explicit shading, if present, matches requested grey']=all(not f or f[0].upper()=='E7E6E6' for f in fills)
 elif n==36:
  ai=images(src,ax);bi=images(pred,bx);checks['exact image retained and resized proportionally']=len(ai)==len(bi)==1 and ai[0][2]==bi[0][2] and abs(bi[0][0]-3240000)<=3600 and abs(bi[0][1]*ai[0][0]-bi[0][0]*ai[0][1])<=max(1,bi[0][0]*ai[0][1]*.005)
 elif n==37:
  checks['first section horizontal margins 2 cm']=len(b.sections)>0 and all(getattr(b.sections[0],k) is not None and abs(getattr(b.sections[0],k).cm-2)<.01 for k in ('left_margin','right_margin'))
  keys=('page_width','page_height','orientation','top_margin','bottom_margin','left_margin','right_margin');checks['section dimensions and untargeted margins unchanged']=len(a.sections)==len(b.sections) and all(getattr(s,k)==getattr(t,k) for i,(s,t) in enumerate(zip(a.sections,b.sections)) for k in keys if i!=0 or k not in ('left_margin','right_margin'))
 elif n==50:
  checks['image bytes and size unchanged']=images(src,ax)==images(pred,bx) and len(images(pred,bx))==1
  bs=list(body(bx));i=next((i for i,e in enumerate(bs) if e.tag==Q('p') and text(e)=='Mesures'),-1);j=next((j for j,e in enumerate(bs) if xp(e,'.//w:drawing')),-1);checks['image immediately after Mesures (allow empty paragraphs)']=i>=0 and j>i and all(e.tag==Q('p') and not text(e).strip() for e in bs[i+1:j])
 elif n==72:
  idx={i for i,p in enumerate(a.paragraphs) if p.style.name=='Heading 2'};checks['all 16 level-two titles blue, other paragraph colours unchanged']=len(idx)==16 and target_fmt(a,b,idx,'color','0000FF')
 elif n in (78,100):
  ok,add=subseq_with_additions(ab,bb);checks['complete original body preserved in order']=ok;checks['new nonempty content added']=any(v[0]=='p' and v[1].strip() for _,v in add)
  if n==78:checks['new summary follows title and precedes first chapter']=bool(add) and add[0][0] in (1,2)
  checks['header/footer preserved']=same_furniture(ax,bx)
 elif n==93:
  word=lambda x:sum(len(re.findall(r'\S+',v)) for k,v in x if k=='p');checks['body text shorter than source']=word(bb)<word(ab);checks['nonempty result']=word(bb)>0
 return [{'check':'task audit: '+k,'ok':bool(v)} for k,v in checks.items()]
