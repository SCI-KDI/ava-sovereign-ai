"""Outcome-only checks for the fictional administrative template (no solver imports)."""
import re, unicodedata
from pathlib import Path
from zipfile import ZipFile
from lxml import etree as E
W='http://schemas.openxmlformats.org/wordprocessingml/2006/main';W14='http://schemas.microsoft.com/office/word/2010/wordml';NS={'w':W,'w14':W14}
q=lambda t:'{'+W+'}'+t

def norm(s):
 s=unicodedata.normalize('NFKC',s).casefold().replace('’',"'").replace('–','-').replace('—','-');s=''.join(c for c in unicodedata.normalize('NFD',s) if unicodedata.category(c)!='Mn');return re.sub(r'\s+',' ',s).strip().rstrip('.').strip()
def text(e):
 return ''.join(('\n' if x.tag==q('br') else x.text or '') for x in e.xpath('.//w:t[not(ancestor::w:del or ancestor::w:moveFrom)] | .//w:br[not(ancestor::w:del or ancestor::w:moveFrom)]',namespaces=NS))
def cell_text(c):return '\n'.join(text(p) for p in c.xpath('.//w:p[not(ancestor::w:del or ancestor::w:moveFrom)]',namespaces=NS))
def matrix(t):return [[cell_text(c) for c in r.xpath('./w:tc',namespaces=NS)] for r in t.xpath('./w:tr',namespaces=NS)]
def load(p):
 with ZipFile(p) as z:return {n:E.fromstring(z.read(n)) for n in z.namelist() if n.endswith('.xml') and n.startswith('word/')}
def body(d):return d['word/document.xml'].find(q('body'))
def tables(d):return body(d).findall(q('tbl'))
def style(p):
 n=p.find(q('pPr'));s=n.find(q('pStyle')) if n is not None else None;return s.get(q('val')) if s is not None else ''
def headings(d):return [(text(p),style(p)) for p in body(d).findall(q('p')) if re.match(r'^\d+(?:\.\d+)*\s',text(p)) and style(p).lower().startswith('heading')]
def segments(d):
 result={'cover':[]};s='cover'
 for e in body(d):
  if e.tag==q('p') and style(e).lower().startswith('heading'):
   m=re.match(r'^(\d+(?:\.\d+)*)\s',text(e))
   if m:s=m.group(1);result.setdefault(s,[]);continue
  if e.tag!=q('sectPr'):result[s].append(e)
 return result

def marked(s):return norm(s) in ('x','[x]','☒','☑','✓','✔','☐x','x☐','☐ x','x ☐','[✓]')
def cell_mark(c):
 native=c.xpath('.//w14:checkbox/w14:checked/@w14:val',namespaces=NS)
 return any(x in ('1','true','on') for x in native) or marked(cell_text(c))
def cell_clear(c):
 return not cell_mark(c) and norm(cell_text(c)) in ('','☐','[ ]','□')
def paragraph_choices(p,labels):
 # Choice labels may be in separate runs or adjacent to native SDTs. Accept native checked state
 # and explicit visible marks; evaluate each option rather than counting marks globally.
 text_p=text(p);visible=norm(text_p);out={}
 controls=p.xpath('.//w:sdt[w:sdtPr/w14:checkbox]',namespaces=NS)
 for e in controls:
  alias=e.xpath('./w:sdtPr/w:alias/@w:val',namespaces=NS)
  checked=e.xpath('./w:sdtPr/w14:checkbox/w14:checked/@w14:val',namespaces=NS)
  if alias:
   for label in labels:
    if norm(alias[0]) in (norm(label),norm('Impact '+label),norm('Priorité '+label),norm('Décision '+label),norm('Résultat '+label)):
     out[label]=any(x in ('1','true','on') for x in checked) or marked(text(e))
 # Match a mark immediately before each option; exclude overlapping labels (e.g. Réussi).
 for label in sorted(labels,key=len,reverse=True):
  n=norm(label)
  pattern=r'(?:^|\s|:)\s*(\[x\]|\[ \]|☒|☑|☐|□|✓|✔|x)\s*'+re.escape(n)+r'(?=\s*(?:\[|☒|☑|☐|□|✓|✔|x\s|$))'
  m=re.search(pattern,visible)
  if m:out[label]=out.get(label,False) or marked(m.group(1))
  elif n in visible and label not in out:
   # A label with no explicit checkbox is allowed to be unselected, not silently removed.
   out[label]=False
 return out

def para_lines(seg):return [text(p) for p in seg if p.tag==q('p') and text(p).strip()]
def signature(seg):
 return [(('p',style(e),text(e),tuple(e.xpath('.//w14:checked/@w14:val',namespaces=NS))) if e.tag==q('p') else ('t',matrix(e),tuple(e.xpath('.//w14:checked/@w14:val',namespaces=NS)))) for e in seg if e.tag in (q('p'),q('tbl'))]
def furniture(d):
 # Compare visible header/footer content and field instructions, ignoring cached page numbers.
 return sorted((n.split('/')[1].split('.')[0].rstrip('0123456789'), re.sub(r'\d+','',text(x)),tuple(x.xpath('.//w:instrText/text()',namespaces=NS))) for n,x in d.items() if re.match(r'word/(header|footer)\d+\.xml$',n))

def qualify(row,fixtures,pred):
 if row['requirements'].get('family')=='pv':
  from pv_checks import qualify as qualify_pv
  return qualify_pv(row,fixtures,pred)
 req=row['requirements'];a=load(fixtures/row['inputs'][0]);b=load(pred);ss=segments(a);ps=segments(b);ta=tables(a);tb=tables(b);out=[]
 def add(label,ok):out.append({'check':'realworld: '+label,'ok':bool(ok)})
 add('all numbered heading texts and hierarchy preserved',headings(a)==headings(b))
 add('all nine native tables preserved',len(ta)==len(tb)==9)
 add('header/footer content and fields preserved',furniture(a)==furniture(b))
 add('page setup and section count preserved',[(x.tag,tuple(sorted(x.attrib.items()))) for x in body(a).xpath('.//w:sectPr/w:pgSz | .//w:sectPr/w:pgMar',namespaces=NS)]==[(x.tag,tuple(sorted(x.attrib.items()))) for x in body(b).xpath('.//w:sectPr/w:pgSz | .//w:sectPr/w:pgMar',namespaces=NS)])
 add('TOC field retained',any('TOC' in s for s in body(b).xpath('.//w:instrText/text()',namespaces=NS)))
 # Structural tables: row labels, exact headers and dimensions; only risk table may gain a row.
 if len(tb)!=9:return out
 expected_locations=['cover','cover','1','5.1','6.1','8','10','12','13']
 actual_locations=[key for key,elems in ps.items() for e in elems if e.tag==q('tbl')]
 add('each table remains in its intended section',actual_locations==expected_locations)
 add('cover title and static labels preserved',all(v in para_lines(ps['cover']) for v in para_lines(ss['cover'])[:2]))
 for i,(x,y) in enumerate(zip(ta,tb)):
  mx,my=matrix(x),matrix(y);expected_rows=req.get('allowed_risk_rows',2)+1 if i==6 else len(mx)
  add(f'table {i+1}: header, row/column geometry',len(my)==expected_rows and my[0]==mx[0] and all(len(r)==len(mx[0]) for r in my))
  if i in (0,2,3,4,5,7,8):add(f'table {i+1}: row labels preserved',[r[0] for r in my[1:]]==[r[0] for r in mx[1:]])
 for i,values in req.get('tables',{}).items():
  i=int(i);my=matrix(tb[i]);off=1 if i in (0,2,5,7) else 0
  for j,vs in enumerate(values,1):
   for k,v in enumerate(vs,off):
    got=my[j][k] if j<len(my) and k<len(my[j]) else None
    add(f'table {i+1}, row {j}, col {k+1}: expected value',got is not None and norm(got)==norm(v))
 for i,values in req.get('matrices',{}).items():
  i=int(i);rows=tb[i].xpath('./w:tr',namespaces=NS);cols=matrix(tb[i])[0][1:]
  for j,v in enumerate(values,1):
   cells=rows[j].xpath('./w:tc',namespaces=NS)[1:] if j<len(rows) else []
   add(f'matrix {i+1} row {j}: exactly correct selection',len(cells)==len(cols) and all(cell_mark(c) if norm(col)==norm(v) else cell_clear(c) for col,c in zip(cols,cells)))
 for s,expected in req.get('choices',{}).items():
  labels=[]
  # Recover the allowed labels from original native controls, not from solver output.
  for e in ss.get(s,[]):
   if e.tag!=q('p'):continue
   for alias in e.xpath('.//w:sdt[w:sdtPr/w14:checkbox]/w:sdtPr/w:alias/@w:val',namespaces=NS):
    labels.append(re.sub(r'^(Impact|Priorité|Décision|Résultat) ','',alias))
  actual={}
  for e in ps.get(s,[]):
   if e.tag==q('p'):actual.update(paragraph_choices(e,labels))
  add(f'section {s}: exactly requested choices',set(actual)==set(labels) and {k for k,v in actual.items() if v}==set(expected))
 for s,lines in req.get('lines',{}).items():
  actual=para_lines(ps.get(s,[]))
  for label,v in lines.items():
   add(f'section {s}: {label}',any(norm(p).startswith(norm(label)) and norm(p[len(label):])==norm(v) for p in actual))
 for s,expect in req.get('prose',{}).items():
  actual=para_lines(ps.get(s,[]));joined=norm(' '.join(actual))
  add(f'section {s}: placeholder replaced',bool(actual) and 'a renseigner' not in joined)
  if 'exact_paragraphs' in expect:add(f'section {s}: requested paragraphs',list(map(norm,actual))==list(map(norm,expect['exact_paragraphs'])))
  else:
   for j,group in enumerate(expect['concepts'],1):add(f'section {s}: required fact {j}',any(norm(x) in joined for x in group))
 for i,j,k in req.get('multiline_cells',[]):
  my=matrix(tb[i]);add(f'table {i+1} row {j} cell {k+1}: real multiline content',j<len(my) and k<len(my[j]) and '\n' in my[j][k])
 if req.get('singleline_tables'):
  add('no explicit multiline values in table cells',all('\n' not in v for t in tb for row in matrix(t) for v in row))
 if req.get('native_cover'):
  c=tb[0];add('native dropdown controls retained',len(c.xpath('.//w:dropDownList',namespaces=NS))==2);add('native date control retained',len(c.xpath('.//w:date',namespaces=NS))==1)
  options=lambda t:[[e.get(q('value')) for e in dd.findall(q('listItem'))] for dd in t.xpath('.//w:dropDownList',namespaces=NS)]
  add('dropdown choices retained',options(c)==options(ta[0]))
  add('date control stores requested date',any(v.startswith('2028-03-18') for v in c.xpath('.//w:date/@w:fullDate',namespaces=NS)))
  add('history table unmodified',matrix(ta[1])==matrix(tb[1]))
 if 'unchanged_except' in req:
  allowed=set(req['unchanged_except']);add('all sections outside request unchanged',set(ss)==set(ps) and all(signature(v)==signature(ps[k]) for k,v in ss.items() if k not in allowed))
 return out
