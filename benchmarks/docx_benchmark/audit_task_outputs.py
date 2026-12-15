"""Reevaluate selected task outcomes on CPU, leaving the original run untouched."""
import argparse,json
from pathlib import Path
import benchmark as b
from task_checks import legacy_checks,IDS
from collections import Counter

def main():
 p=argparse.ArgumentParser(description=__doc__);p.add_argument('run',type=Path);p.add_argument('--out',type=Path);args=p.parse_args();run=args.run.resolve();rows=json.loads((run/'oracles.json').read_text(encoding='utf8'));result=[]
 for r in rows:
  if not r['id'].startswith('AVA-') or int(r['id'].split('-')[1]) not in IDS:continue
  pred=run/'predictions'/r['id']/'pred.docx';checks=[];state='NO_DOCUMENT'
  if pred.exists():
   try:checks=legacy_checks(r,b.ROOT/'fixtures',pred);state='CHECKS_PASS_REVIEW_REQUIRED' if checks and all(x['ok'] for x in checks) else 'CHECKS_FAIL'
   except Exception as ex:state='EVALUATOR_ERROR';checks=[{'check':str(ex),'ok':False}]
  result.append({'id':r['id'],'status':state,'checks':checks})
 out={'counts':dict(Counter(x['status'] for x in result)),'cases':result};print(json.dumps(out,ensure_ascii=False,indent=2))
 if args.out:b.dump(args.out,out)
if __name__=='__main__':main()
