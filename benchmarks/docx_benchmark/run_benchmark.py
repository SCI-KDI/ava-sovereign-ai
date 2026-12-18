#!/usr/bin/env python3
"""Run real AVA public calls against an OpenAI-compatible inference server.
Only the OpenWebUI file/attachment transport is emulated; no LLM or engine patch.
"""
from __future__ import annotations
import argparse, asyncio, csv, datetime as dt, hashlib, importlib.util, inspect, json, os, platform, shutil, signal, subprocess, sys, time, traceback, uuid
from collections import Counter
from importlib import metadata
from pathlib import Path
from urllib.parse import urlsplit
import aiohttp
from aiohttp import web
import benchmark as bench
ROOT=Path(__file__).resolve().parent
TOKEN='ava-bench-loopback-files-only'
SMOKE={'AVA-001','AVA-005','AVA-007','AVA-008','AVA-016','AVA-030','AVA-040','AVA-043','AVA-045','AVA-054','AVA-061','AVA-067','EXTRA-001','EXTRA-004','EXTRA-007','EXTRA-008'}

def load(p):return json.loads(Path(p).read_text(encoding='utf-8'))
def dump(p,o):
 p=Path(p);tmp=p.with_suffix(p.suffix+'.tmp');tmp.write_text(json.dumps(o,ensure_ascii=False,indent=2,default=str)+'\n',encoding='utf-8');tmp.replace(p)
def module(path):
 spec=importlib.util.spec_from_file_location('ava_benchmark_engine',path);m=importlib.util.module_from_spec(spec);sys.modules[spec.name]=m;spec.loader.exec_module(m);return m

def key():return os.environ.get('AVA_LLM_API_KEY') or 'EMPTY'

def safe_config(c):
 forbidden={'llm_api_key','llm_base_url','llm_model','internal_openwebui_base_url','public_openwebui_base_url'}
 if forbidden & set(c):raise ValueError('Configurer endpoint/modele via CLI et cle via AVA_LLM_API_KEY, pas dans valves.json.')
 return c

def public_report(text):
 marker='RAPPORT_AVA:'
 if marker not in text:return None
 try:return json.JSONDecoder().raw_decode(text.rsplit(marker,1)[1].lstrip())[0]
 except (ValueError,TypeError):return None

class Files:
 def __init__(self,inputs,folder):
  self.files=inputs;self.folder=folder;self.uploads=[];self.requests=[];self.upload_dir=folder/'uploads';self.upload_dir.mkdir(exist_ok=True)
 def auth(self,req):
  if req.headers.get('Authorization')!='Bearer '+TOKEN:raise web.HTTPUnauthorized()
 async def fetch(self,req):
  self.auth(req);fid=req.match_info['fid'];self.requests.append({'method':'GET','id':fid,'kind':'content'});p=self.files.get(fid)
  if not p:raise web.HTTPNotFound()
  return web.FileResponse(p,headers={'Content-Disposition':f'attachment; filename="{p.name}"'})
 async def processed(self,req):
  self.auth(req);self.requests.append({'method':'GET','id':req.match_info['fid'],'kind':'processed','status':404})
  # Trigger AVA's own native DOCX extraction. Do not fabricate RAG output.
  raise web.HTTPNotFound(text='Processed OpenWebUI text unavailable in standalone benchmark')
 async def upload(self,req):
  self.auth(req);reader=await req.multipart();part=await reader.next()
  if part is None or part.name!='file':raise web.HTTPBadRequest()
  payload=bytearray()
  while True:
   chunk=await part.read_chunk()
   if not chunk:break
   payload.extend(chunk)
   if len(payload)>80*1024*1024:raise web.HTTPRequestEntityTooLarge(max_size=80*1024*1024,actual_size=len(payload))
  fid=str(uuid.uuid4());p=self.upload_dir/(fid+'.docx');p.write_bytes(payload);filename=Path(part.filename or 'output.docx').name
  self.uploads.append({'id':fid,'filename':filename,'path':str(p.relative_to(self.folder)),'size':len(payload),'sha256':bench.sha(p)})
  self.requests.append({'method':'POST','id':fid,'kind':'upload','process':req.query.get('process')})
  return web.json_response({'id':fid,'filename':filename,'meta':{'name':filename,'size':len(payload),'content_type':'application/vnd.openxmlformats-officedocument.wordprocessingml.document'}},status=201)
 async def start(self):
  app=web.Application(client_max_size=80*1024*1024);app.router.add_get('/api/v1/files/{fid}/content',self.fetch);app.router.add_get('/api/v1/files/{fid}/content/',self.fetch);app.router.add_get('/api/v1/files/{fid}/data/content',self.processed);app.router.add_post('/api/v1/files/',self.upload);app.router.add_post('/api/v1/files',self.upload)
  runner=web.AppRunner(app,access_log=None);await runner.setup();site=web.TCPSite(runner,'127.0.0.1',0);await site.start();port=runner.addresses[0][1];return runner,f'http://127.0.0.1:{port}'

async def worker(run,cid):
 run=Path(run);case_dir=run/'predictions'/cid;case_dir.mkdir(parents=True,exist_ok=True);a=load(case_dir/'input.json')['arguments'];config=load(run/'config.json');inp=load(run/'inputs.json');started=time.monotonic();events=[];fs=None;server=None;report=None;response='';error=None
 try:
  m=module(run/'ava.py');t=m.Tools();fileids={a.get('source_file_id'),a.get('template_file_id'),*(a.get('reference_file_ids') or []),*(a.get('image_file_ids') or [])}-{None,''}
  paths={k:ROOT/inp['files'][k]['path'] for k in fileids};fs=Files(paths,case_dir);server,url=await fs.start()
  vals=dict(config['valves'],llm_base_url=config['base_url'],llm_model=config['model'],llm_api_key=key(),internal_openwebui_base_url=url,public_openwebui_base_url=url)
  unknown=set(vals)-set(t.Valves.model_fields)
  if unknown:raise ValueError(f'Valves incompatibles: {sorted(unknown)}')
  t.valves=t.Valves(**vals)
  refs=[{'id':k,'type':'file','name':p.name,'file':{'id':k,'filename':p.name,'meta':{'name':p.name}}} for k,p in sorted(paths.items())]
  async def emit(e):events.append({'elapsed_s':round(time.monotonic()-started,3),'event':e})
  msg=[{'role':'user','content':a['instructions']}];body={'files':list(refs),'messages':msg};meta={'model':{'id':config['model']},'files':list(refs),'chat_id':'local:ava-bench-'+cid,'message_id':cid}
  response=await t.docx_generator(**a,__user__={'id':'ava-benchmark','token':TOKEN},__request__=None,__event_emitter__=emit,__metadata__=meta,__body__=body,__files__=list(refs),__message_id__=cid,__messages__=msg)
  report=public_report(response)
 except Exception as exc:
  error=f'{type(exc).__name__}: {exc}';traceback.print_exc()
 finally:
  if server:await server.cleanup()
  dump(case_dir/'events.json',events)
  uploads=fs.uploads if fs else [];dump(case_dir/'file_transport.json',{'requests':fs.requests if fs else [],'uploads':uploads})
  if uploads:
   selected=next((u for u in uploads if report and u['id']==report.get('file_id')),uploads[-1]);shutil.copyfile(case_dir/selected['path'],case_dir/'pred.docx')
  code=(report or {}).get('error',{}).get('code','');state=(report or {}).get('status');ok=state in ('success','success_with_fallback') and len(uploads)==1 and (report or {}).get('file_id')==uploads[0]['id'] and not error
  if ok:status='PRODUCED'
  elif error or uploads or state in ('success','success_with_fallback') or not report or code in ('UNEXPECTED_ERROR','LLM_HTTP_ERROR','LLM_RESPONSE_INVALID','MISSING_LLM_MODEL','UPLOAD_FAILED','SOURCE_DOWNLOAD_FAILED'):status='ERROR'
  else:status='REFUSED'
  dump(case_dir/'response.json',{'id':cid,'status':status,'ava_report':report,'raw_response':response,'error':error,'error_code':code,'elapsed_s':round(time.monotonic()-started,3),'uploads':len(uploads)})
 return 0

def log_metrics(path):
 count=0;usage_events=0;tokens=Counter();times=0.0
 if path.exists():
  for line in path.read_text(encoding='utf8',errors='replace').splitlines():
   if not line.startswith('[AVA '):continue
   try:e=json.loads(line.split('] ',1)[1]);data=e.get('data',{})
   except (ValueError,IndexError):continue
   if e.get('event')=='moduleC.llm_duration':count+=1;times+=float(data.get('elapsed_ms',0))/1000
   if e.get('event')=='moduleC.llm_usage':
    usage_events+=1;tokens.update({k:v for k,v in data.items() if k in ('prompt_tokens','completion_tokens','total_tokens') and type(v) is int})
 return {'llm_calls_observed':count if count or usage_events else None,'llm_usage_events':usage_events,'llm_seconds_observed':round(times,3) if count else None,**{k:tokens[k] if k in tokens else None for k in ('prompt_tokens','completion_tokens','total_tokens')}}

async def probe(base,model,vals):
 url=base.rstrip('/');url=url if url.endswith('/chat/completions') else url+'/chat/completions'
 payload={'model':model,'stream':False,'max_tokens':64,'temperature':vals['llm_temperature'],'messages':[{'role':'system','content':'Return only JSON. /think' if vals['llm_enable_thinking'] else 'Return only JSON. /no_think'},{'role':'user','content':'Return {"ok":true}'}],'chat_template_kwargs':{'enable_thinking':vals['llm_enable_thinking']}}
 async with aiohttp.ClientSession(timeout=aiohttp.ClientTimeout(total=min(120,vals['llm_timeout_seconds']))) as s:
  async with s.post(url,json=payload,headers={'Authorization':'Bearer '+key()}) as r:
   raw=await r.text();r.raise_for_status();data=json.loads(raw);assert data.get('choices'),'No choices in inference reply';return {'http_status':r.status,'served_model':data.get('model'),'usage':data.get('usage'),'finish_reason':data['choices'][0].get('finish_reason'),'content':data['choices'][0].get('message',{}).get('content')}

def selected_cases(inp,args):
 if args.cases:ids=set(x.strip() for x in args.cases.split(',') if x.strip());assert ids<=set(x['id'] for x in inp['cases']),'Unknown case id';return [x for x in inp['cases'] if x['id'] in ids]
 return [x for x in inp['cases'] if (args.suite=='full-expanded' or (args.suite=='realworld' and x['id'].startswith('RW-')) or (args.suite=='realworld-pv' and x['id'].startswith('RW-') and int(x['id'][3:])>=11) or (args.suite=='realworld-boreal' and x['id'].startswith('RW-') and int(x['id'][3:])<=10) or (args.suite=='full' and not x['id'].startswith('RW-')) or (args.suite=='all' and not x['id'].startswith(('QUAL-','RW-'))) or (args.suite=='qualification' and x['id'].startswith('QUAL-')) or (args.suite=='core' and x['id'].startswith('AVA-')) or (args.suite=='extended' and not x['id'].startswith(('STRESS-','QUAL-','RW-'))) or (args.suite=='stress' and x['id'].startswith('STRESS-')) or (args.suite=='smoke' and x['id'] in SMOKE))]

def validate_inputs(inp):
 for fid,d in inp['files'].items():
  p=(ROOT/d['path']).resolve();assert p.is_relative_to(ROOT/'fixtures') and p.is_file() and bench.sha(p)==d['sha256'],f'Fixture changed or missing: {d["path"]}'
 assert len({c['id'] for c in inp['cases']})==len(inp['cases'])

def evaluate_run(run,rows):
 report=bench.evaluate(rows,ROOT/'fixtures',run/'predictions',run/'reviews.json');dump(run/'evaluation.json',report)
 result=[]
 for e in report['cases']:
  folder=run/'predictions'/e['id'];r=load(folder/'response.json') if (folder/'response.json').exists() else {};result.append({'id':e['id'],'level':e['level'],'intent':e['intent'],'kind':e['kind'],'execution_status':r.get('status','MISSING'),'evaluation_status':e['status'],'error_code':r.get('error_code',''),'elapsed_s':r.get('elapsed_s'),**log_metrics(folder/'console.log')})
 with (run/'summary.csv').open('w',encoding='utf-8',newline='') as f:
  w=csv.DictWriter(f,fieldnames=list(result[0]));w.writeheader();w.writerows(result)
 summary={'expected':len(rows),'execution':dict(Counter(r['execution_status'] for r in result)),'evaluation':report['counts'],'strict_pass_rate':report['strict_pass_rate'],'total_case_seconds':round(sum(r['elapsed_s'] or 0 for r in result),3)};dump(run/'summary.json',summary);print(json.dumps(summary,ensure_ascii=False,indent=2),flush=True)

def main():
 p=argparse.ArgumentParser(description=__doc__);p.add_argument('--base-url',default=os.environ.get('AVA_LLM_BASE_URL','http://127.0.0.1:8000/v1'));p.add_argument('--model',default=os.environ.get('AVA_LLM_MODEL',''));p.add_argument('--engine',type=Path,default=ROOT/'ava.py');p.add_argument('--valves',type=Path,default=ROOT/'valves.json');p.add_argument('--suite',choices=['smoke','core','extended','stress','all','qualification','full','realworld','realworld-pv','realworld-boreal','full-expanded'],default='core');p.add_argument('--cases');p.add_argument('--run-dir',type=Path);p.add_argument('--case-timeout',type=int,default=2400);p.add_argument('--list',action='store_true');p.add_argument('--check-only',action='store_true');p.add_argument('--skip-probe',action='store_true');p.add_argument('--evaluate',type=Path);p.add_argument('--worker',nargs=2,metavar=('RUN','CASE'),help=argparse.SUPPRESS);args=p.parse_args()
 if args.worker:return asyncio.run(worker(*args.worker))
 if args.evaluate:
  run=args.evaluate.resolve();validate_inputs(load(run/'inputs.json'));sel=load(run/'selected_ids.json');allrows=load(run/'oracles.json');evaluate_run(run,[r for r in allrows if r['id'] in sel]);return 0
 inp=load(ROOT/'inputs.json');validate_inputs(inp);chosen=selected_cases(inp,args);assert chosen,'No case selected'
 if args.list:
  for c in chosen:print(c['id'],c['arguments']['document_intent'],c['arguments']['instructions'])
  return 0
 if not args.model:p.error('--model (served model ID) or AVA_LLM_MODEL required')
 if args.case_timeout<=0:p.error('--case-timeout must be positive')
 u=urlsplit(args.base_url)
 if u.scheme not in ('http','https') or not u.hostname or u.username or u.password or u.query or u.fragment:p.error('Provide a base URL without credentials, query or fragment.')
 vals=safe_config(load(args.valves));engine=args.engine.resolve();m=module(engine);t=m.Tools();public=inspect.signature(t.docx_generator);unknown=set(vals)-set(t.Valves.model_fields)
 if unknown:p.error(f'Unknown Valves: {sorted(unknown)}')
 for c in chosen:public.bind(**c['arguments'])
 print(f'Engine {engine.name} / {getattr(m,"VERSION","unknown")} / {len(chosen)} cases; model {args.model}; endpoint {args.base_url}',flush=True)
 pr=None
 if not args.skip_probe:
  try:pr=asyncio.run(probe(args.base_url,args.model,vals));print('Inference preflight:',json.dumps(pr,ensure_ascii=False),flush=True)
  except Exception as e:print(f'Inference preflight failed: {e}',file=sys.stderr);return 2
 if args.check_only:return 0
 run=(args.run_dir or ROOT/'runs'/dt.datetime.now().strftime('%Y%m%d-%H%M%S-%f')).resolve();run.mkdir(parents=True,exist_ok=False);(run/'predictions').mkdir();shutil.copyfile(engine,run/'ava.py');shutil.copyfile(ROOT/'inputs.json',run/'inputs.json');shutil.copyfile(ROOT/'review_template.json',run/'review_template.json');rows=bench.cases(True,True,True,True);dump(run/'oracles.json',rows);dump(run/'selected_ids.json',[c['id'] for c in chosen]);dump(run/'config.json',{'base_url':args.base_url,'model':args.model,'valves':vals,'engine_version':getattr(m,'VERSION',None),'engine_sha256':bench.sha(run/'ava.py'),'evaluator_sha256':bench.sha(ROOT/'benchmark.py'),'runner_sha256':bench.sha(Path(__file__).resolve()),'inputs_sha256':bench.sha(run/'inputs.json'),'case_timeout_s':args.case_timeout,'python':sys.version,'platform':platform.platform(),'libreoffice':shutil.which('libreoffice'),'dependencies':{x:metadata.version(x) for x in ('python-docx','aiohttp','pydantic','lxml')},'preflight':pr,'corpus_version':inp['corpus_version']})
 (run/'pip-freeze.txt').write_text(subprocess.check_output([sys.executable,'-m','pip','freeze'],text=True),encoding='utf-8')
 print(f'Run directory: {run}',flush=True)
 for i,c in enumerate(chosen,1):
  cid=c['id'];folder=run/'predictions'/cid;folder.mkdir();dump(folder/'input.json',c);print(f'[{i}/{len(chosen)}] {cid} ...',flush=True);start=time.monotonic()
  with (folder/'console.log').open('w',encoding='utf8') as log:
   proc=subprocess.Popen([sys.executable,str(Path(__file__).resolve()),'--worker',str(run),cid],stdout=log,stderr=subprocess.STDOUT,start_new_session=(os.name=='posix'))
   try:rc=proc.wait(timeout=args.case_timeout)
   except (subprocess.TimeoutExpired,KeyboardInterrupt) as e:
    if os.name=='posix':os.killpg(proc.pid,signal.SIGKILL)
    else:proc.kill()
    proc.wait();dump(folder/'response.json',{'id':cid,'status':'TIMEOUT' if isinstance(e,subprocess.TimeoutExpired) else 'ERROR','error_code':'CASE_TIMEOUT' if isinstance(e,subprocess.TimeoutExpired) else 'INTERRUPTED','elapsed_s':round(time.monotonic()-start,3)})
    if isinstance(e,KeyboardInterrupt):evaluate_run(run,[r for r in rows if r['id'] in {z['id'] for z in chosen}]);return 130
    rc=0
  if not (folder/'response.json').exists():dump(folder/'response.json',{'id':cid,'status':'ERROR','error_code':f'WORKER_EXIT_{rc}','elapsed_s':round(time.monotonic()-start,3)})
  r=load(folder/'response.json');print(f'  {r["status"]} {r.get("error_code","")} ({r.get("elapsed_s")} s)',flush=True)
 evaluate_run(run,[r for r in rows if r['id'] in {c['id'] for c in chosen}]);return 0
if __name__=='__main__':raise SystemExit(main())
