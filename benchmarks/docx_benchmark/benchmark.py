"""Independent benchmark harness. Not an AVA adapter or complete OOXML validator."""
import argparse, csv, hashlib, json, posixpath, re, shutil, sys
from collections import Counter
from pathlib import Path
from urllib.parse import unquote, urlsplit
from zipfile import ZipFile
from lxml import etree as E

ROOT=Path(__file__).resolve().parent
W='http://schemas.openxmlformats.org/wordprocessingml/2006/main'
NS={'w':W,'r':'http://schemas.openxmlformats.org/officeDocument/2006/relationships','wp':'http://schemas.openxmlformats.org/drawingml/2006/wordprocessingDrawing'}

def dump(path,obj): path.write_text(json.dumps(obj,ensure_ascii=False,indent=2)+'\n',encoding='utf8')
def sha(path): return hashlib.sha256(path.read_bytes()).hexdigest()
def name_to_file(name): return name if '.' in name else name+'.docx'
def cases(stress=False, extra=False, qualification=False, realworld=False):
    rows=[]
    for src,prefix in [('cases.psv','AVA'), *([('extra.psv','EXTRA')] if extra else []), *([('stress.psv','STRESS')] if stress else []), *([('qualification.psv','QUAL')] if qualification else [])]:
        with (ROOT/src).open(encoding='utf8') as f:
            for i,r in enumerate(csv.DictReader(f,delimiter='|'),1):
                assert None not in r and all(r.values()),(src,i,r)
                r['id']=f'{prefix}-{i:03}';r['level']=int(r['level']);r['inputs']=[] if r['inputs']=='-' else [name_to_file(x) for x in r['inputs'].split(',')];r['auto']=[] if r['auto']=='-' else r['auto'].split(';');rows.append(r)
    if realworld:
        rows.extend(json.loads((ROOT/'realworld_tasks.json').read_text(encoding='utf8')))
        rows.extend(json.loads((ROOT/'pv_tasks.json').read_text(encoding='utf8')))
    return rows

def read_doc(path):
    """Parse ZIP/XML and check internal OPC relationships; deliberately not schema validation."""
    with ZipFile(path) as z:
        assert z.testzip() is None,'CRC incorrect'
        names=set(z.namelist()); assert len(names)==len(z.namelist()),'duplicate ZIP names'
        assert {'[Content_Types].xml','_rels/.rels','word/document.xml'}<=names,'missing main parts'
        parser=E.XMLParser(resolve_entities=False,no_network=True)
        xml={n:E.fromstring(z.read(n),parser=parser) for n in names if n.endswith(('.xml','.rels'))}
        root=xml['word/document.xml'];assert root.tag=='{'+W+'}document','invalid main root'
        for n,x in xml.items():
            if not n.endswith('.rels'): continue
            ids=set(); base='' if n=='_rels/.rels' else posixpath.dirname(posixpath.dirname(n))
            for rel in x:
                rid=rel.get('Id'); assert rid and rid not in ids, f'duplicate relationship in {n}';ids.add(rid)
                if rel.get('TargetMode')=='External':continue
                target=rel.get('Target',''); assert target,f'empty target in {n}'
                target=unquote(urlsplit(target).path)
                dest=posixpath.normpath(target.lstrip('/') if target.startswith('/') else posixpath.join(base,target))
                assert dest in names,f'broken relation {n} -> {dest}'
        # paragraph text in accepted/current view, not concatenated across paragraphs
        paras=[''.join(p.xpath('.//w:t[not(ancestor::w:del or ancestor::w:moveFrom)]/text()',namespaces=NS)) for p in root.xpath('//w:body//w:p',namespaces=NS)]
        return root,xml,names,paras

def norm(s): return ' '.join(s.split())
def check(rule, data):
    root,xml,names,paras=data; text='\n'.join(norm(p) for p in paras)
    typ,arg=rule.split(':',1)
    if typ=='has':return norm(arg) in text
    if typ=='absent':return norm(arg) not in text
    if typ=='count':
        n,s=arg.split(':',1);return text.count(norm(s))==int(n)
    if typ=='part':return arg in names
    if typ=='endnote':return 'word/endnotes.xml' in xml and any(norm(arg) == norm(''.join(n.xpath('.//w:t/text()',namespaces=NS))) for n in xml['word/endnotes.xml'].xpath('//w:endnote',namespaces=NS))
    if typ=='xpath':return bool(root.xpath(arg,namespaces=NS))
    raise ValueError('Unknown rule '+rule)

def name_oracle(cid,source,pred):
    amap={'AVA-002':('anon1.docx','Alfred'),'AVA-003':('anon1.docx','Alfred'),'AVA-004':('anon1.docx','Alfred'),'AVA-005':('anon1.docx','Alfred'),'AVA-013':('anon2.docx','[PERSONNE]'),'AVA-095':('anon2.docx','[PERSONNE]')}
    if cid not in amap:return None
    fname,repl=amap[cid];ann=json.loads((ROOT/'name_spans.json').read_text(encoding='utf8'))[fname]
    assert sha(source/fname)==ann['sha256'],'name annotations require the original exact source'
    original=read_doc(source/fname)[3]; expected=original.copy()
    for i,spans in ann['paragraphs'].items():
        i=int(i);t=expected[i]
        for start,end in reversed(spans): t=t[:start]+repl+t[end:]
        expected[i]=t
    return pred[3]==expected

def transfer_checks(row, fixtures, pred_path, pred):
    """Targeted native invariants, not full OOXML conformance or a visual oracle."""
    if row['intent']!='transfer_style' or not row['inputs'] or row['id']=='EXTRA-004':return []
    src_path=fixtures/row['inputs'][0];a,ax,_,ap=read_doc(src_path);z,zx,_,zp=pred
    q=lambda n:'{'+W+'}'+n
    def visible(root,reject=False):
        result=[]
        for p in root.xpath('//w:body//w:p',namespaces=NS):
            expr='.//w:t[not(ancestor::w:ins or ancestor::w:moveTo)]/text() | .//w:delText[not(ancestor::w:ins or ancestor::w:moveTo)]/text()' if reject else './/w:t[not(ancestor::w:del or ancestor::w:moveFrom)]/text()'
            text=''.join(p.xpath(expr,namespaces=NS));
            if text:result.append(text)
        return result
    def rev(root):return Counter((x.tag,x.get(q('author')),x.get(q('date')),''.join(x.xpath('.//w:t/text() | .//w:delText/text()',namespaces=NS))) for x in root.xpath('//w:ins | //w:del',namespaces=NS))
    def comments(xml):
        root=xml.get('word/comments.xml')
        return Counter((x.get(q('author')),x.get(q('date')),''.join(x.xpath('.//w:t/text()',namespaces=NS))) for x in root.xpath('//w:comment',namespaces=NS)) if root is not None else Counter()
    def media(path,root,xml):
        rels={r.get('Id'):r.get('Target') for r in xml.get('word/_rels/document.xml.rels',[])}
        with ZipFile(path) as f:return Counter(hashlib.sha256(f.read(posixpath.normpath(posixpath.join('word',rels[x])))).hexdigest() for x in root.xpath('//*[local-name()="blip"]/@*[local-name()="embed"]') if x in rels)
    checks={'accepted body text order':visible(a)==visible(z),'rejected body text order':visible(a,True)==visible(z,True),'inline revision signatures':rev(a)==rev(z),'comment text author date':comments(ax)==comments(zx),'body media hashes':media(src_path,a,ax)==media(pred_path,z,zx),'native page break count':len(a.xpath('//w:br[@w:type="page"]',namespaces=NS))==len(z.xpath('//w:br[@w:type="page"]',namespaces=NS)),'table count':len(a.xpath('//w:tbl',namespaces=NS))==len(z.xpath('//w:tbl',namespaces=NS))}
    # The report explicitly requires preserving its landscape annex; other transfers may adopt target page setup.
    if row['id']=='AVA-067':checks['section orientation sequence']=[x.get(q('orient'),'portrait') for x in a.xpath('//w:sectPr/w:pgSz',namespaces=NS)]==[x.get(q('orient'),'portrait') for x in z.xpath('//w:sectPr/w:pgSz',namespaces=NS)]
    return [{'check':'transfer: '+k,'ok':v} for k,v in checks.items()]

def track_on(xml):
    s=xml.get('word/settings.xml');
    if s is None:return False
    a=s.find('{'+W+'}trackRevisions');return a is not None and a.get('{'+W+'}val','true').lower() not in ('0','false','off')

def source_role(r):
    # These roles are evaluation metadata. They are not passed to the solver in end-to-end track.
    docs=[x for x in r['inputs'] if x.endswith('.docx')]
    return docs[0] if docs and r['intent'] in ('edit_document','fill_template','transfer_style') else None

def validate(rows,fixtures):
    assert len({r['id'] for r in rows})==len(rows)
    docs={}
    for r in rows:
        for fn in r['inputs']:
            path=fixtures/fn
            assert path.is_file(),f'{r["id"]}: missing {path}'
            if path.suffix=='.docx' and fn not in docs:docs[fn]=read_doc(path)
        for rule in r['auto']:
            if rule.startswith('xpath:'):E.XPath(rule[6:],namespaces=NS)
            else: assert rule.split(':')[0] in ('has','absent','count','part','endnote'),rule
    return docs

def export(rows,fixtures,out):
    validate(rows,fixtures);out.mkdir(parents=True,exist_ok=True)
    for r in rows:
        dest=out/r['id'];dest.mkdir(exist_ok=True)
        for f in r['inputs']:shutil.copyfile(fixtures/f,dest/f)
        # No intent label, oracle, expected operation or reference document in solver view.
        task={'id':r['id'],'instruction':r['instruction'],'files':r['inputs'],'track_changes':{'true':True,'false':False,'inherit':None}[r['tracking']]}
        if r['id'].startswith('RW-'):task.update(source_text=r.get('source_text',''),subject=r.get('subject',''),template=r['inputs'][0],references=r['inputs'][1:])
        dump(dest/'task.json',task)
    print(f'{len(rows)} solver tasks exported to {out}')

def evaluate(rows,fixtures,preds,review_path):
    validate(rows,fixtures)
    manual=json.loads(review_path.read_text(encoding='utf8')) if review_path and review_path.exists() else {}
    results=[]
    for r in rows:
        cid=r['id'];folder=preds/cid;pred=folder/'pred.docx';response=folder/'response.json';checks=[];review=manual.get(cid,{})
        result={'id':cid,'level':r['level'],'intent':r['intent'],'kind':r['kind'],'checks':checks,'oracle':r['oracle']}
        try:
            if r['kind']=='negative':
                if (folder/'uploads').exists() and any((folder/'uploads').glob('*.docx')) and not pred.exists():result['status']='FAIL';checks.append({'check':'no partial publication','ok':False})
                elif not pred.exists() and not response.exists():result['status']='MISSING'
                elif pred.exists() and cid!='AVA-020':result['status']='FAIL';checks.append({'check':'no modified publication','ok':False})
                elif pred.exists() and cid=='AVA-020':
                    # Byte equality is sufficient, not necessary; non-identical no-op needs independent manual verification.
                    data=read_doc(pred);same=sha(pred)==sha(fixtures/'anon1.docx');checks.append({'check':'byte identical no-op (informative)','ok':same});result['status']='NEEDS_REVIEW'
                else:
                    state=json.loads(response.read_text(encoding='utf8')).get('status')
                    result['status']=state if state in ('ERROR','TIMEOUT','MISSING','UNSUPPORTED') else 'NEEDS_REVIEW'
            elif not pred.exists():
                if response.exists():
                    rr=json.loads(response.read_text(encoding='utf8'));state=rr.get('status')
                    result['status']=state if state in ('UNSUPPORTED','REFUSED','TIMEOUT','ERROR') else 'MISSING'
                else:result['status']='MISSING'
            elif response.exists() and json.loads(response.read_text(encoding='utf8')).get('status') in ('ERROR','TIMEOUT','REFUSED','UNSUPPORTED'):
                result['status']='FAIL';checks.append({'check':'no publication on failed request','ok':False})
            else:
                data=read_doc(pred);checks.append({'check':'ZIP/XML/internal relationships','ok':True})
                for rule in r['auto']:checks.append({'check':rule,'ok':check(rule,data)})
                if not cid.startswith('QUAL-'):checks.extend(transfer_checks(r,fixtures,pred,data))
                if cid.startswith('QUAL-'):
                    from qualification_checks import qualify
                    checks.extend(qualify(cid,fixtures,pred))
                if cid.startswith('RW-'):
                    from realworld_checks import qualify as qualify_realworld
                    checks.extend(qualify_realworld(r,fixtures,pred))
                exact=name_oracle(cid,fixtures,data)
                if exact is not None:checks.append({'check':'exact accepted-view text against source spans','ok':exact})
                if r['tracking']!='inherit':checks.append({'check':'final tracking setting','ok':track_on(data[1])==(r['tracking']=='true')})
                else:
                    # All inherit cases in this release use review-enabled source or template; transfer OR policy.
                    docs=[f for f in r['inputs'] if f.endswith('.docx')];expected=any(track_on(read_doc(fixtures/f)[1]) for f in docs)
                    checks.append({'check':'inherited final tracking','ok':track_on(data[1])==expected})
                result['status']='NEEDS_REVIEW' if all(x['ok'] for x in checks) else 'FAIL'
            if result['status']=='NEEDS_REVIEW' and review.get('status') in ('PASS','FAIL') and review.get('evidence') and review.get('reviewer'):
                result['status']=review['status'];result['manual_review']=review
        except Exception as ex:result['status']='ERROR';result['error']=str(ex)
        results.append(result)
    counts=Counter(r['status'] for r in results);positive=[r for r in results if r['kind']=='positive'];negative=[r for r in results if r['kind']=='negative'];n=len(results)
    return {'expected':n,'counts':dict(counts),'strict_pass_rate':counts['PASS']/n,'positive_pass_rate':sum(r['status']=='PASS' for r in positive)/len(positive) if positive else None,'negative_pass_rate':sum(r['status']=='PASS' for r in negative)/len(negative) if negative else None,'by_level':{str(l):dict(Counter(r['status'] for r in results if r['level']==l)) for l in sorted({r['level'] for r in results})},'cases':results}

def main():
    a=argparse.ArgumentParser();a.add_argument('command',choices=['validate','export','evaluate','manifest']);a.add_argument('--fixtures',type=Path,default=ROOT/'fixtures');a.add_argument('--out',type=Path);a.add_argument('--predictions',type=Path,default=ROOT/'predictions');a.add_argument('--reviews',type=Path);a.add_argument('--stress',action='store_true');a.add_argument('--extra',action='store_true');a.add_argument('--qualification',action='store_true');a.add_argument('--realworld',action='store_true');args=a.parse_args();rows=cases(args.stress,args.extra,args.qualification,args.realworld)
    if args.command=='manifest':dump(args.out or ROOT/'manifest.json',rows);return
    if args.command=='validate':
        docs=validate(rows,args.fixtures);print(f'{len(rows)} cases, {len(docs)} DOCX fixtures: input/package and rule syntax checks passed');return
    if args.command=='export':export(rows,args.fixtures,args.out or ROOT/'solver_inputs');return
    report=evaluate(rows,args.fixtures,args.predictions,args.reviews);dump(args.out or ROOT/'results.json',report);print(json.dumps({k:v for k,v in report.items() if k!='cases'},ensure_ascii=False,indent=2))
if __name__=='__main__':main()
