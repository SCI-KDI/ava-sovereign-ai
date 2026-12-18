"""Developer-only builder. Frozen inputs.json is used at runtime, never regenerated implicitly."""
import json, uuid, hashlib
from pathlib import Path
import benchmark as b
ROOT=Path(__file__).resolve().parent
files={str(uuid.uuid5(uuid.NAMESPACE_URL,'ava-bench-v0.1/'+p.name)):{'path':'fixtures/'+p.name,'sha256':b.sha(p)} for p in sorted((ROOT/'fixtures').iterdir()) if p.is_file()}
ids={Path(v['path']).name:k for k,v in files.items()}
entries=[]
for r in b.cases(True,True,True,True):
 docs=[f for f in r['inputs'] if f.endswith('.docx')]; imgs=[f for f in r['inputs'] if not f.endswith('.docx')]; intent=r['intent']; src=tpl=''; refs=[]
 if intent in ('edit_document','transfer_style') and docs:src=ids[docs.pop(0)]
 if intent in ('new_from_style','fill_template','transfer_style') and docs:tpl=ids[docs.pop(0)]
 refs=[ids[x] for x in docs]
 a=dict(document_intent=intent,subject='',instructions=r['instruction'],audience='',document_type='report',language='de' if r['id']=='AVA-071' else 'fr',source_file_id=src,source_text='',maintain_style=True,template_file_id=tpl,analysis_instructions='',redaction_instructions='',image_file_ids=[ids[x] for x in imgs],reference_file_ids=refs,content_edit_instructions='',track_changes={'false':False,'true':True,'inherit':None}[r['tracking']])
 if r['id']=='EXTRA-001':a['source_text']='La commune Nord a confirmé la séance du 17 avril 2026 à 9 h.';a['document_type']='memo'
 if r['id']=='EXTRA-004':a['content_edit_instructions']='Remplace uniquement le délai de 10 jours ouvrables par 15 jours ouvrables.'
 if r['id']=='EXTRA-006':a['language']='de';a['subject']='Öffnungszeiten';a['source_text']='Der Schalter ist am Montag geöffnet.';a['redaction_instructions']='Reprendre exactement le titre et la phrase fournis, sans autre texte.'
 if r['id'].startswith('RW-'):
  a.update(source_text=r.get('source_text',''),subject=r.get('subject',''),document_type=r.get('document_type','fiche de cadrage'),audience='Comité de coordination',redaction_instructions='Français administratif, concis et factuel. Respecter les sources et les champs non étayés.')
 entries.append({'id':r['id'],'level':r['level'],'arguments':a})
b.dump(ROOT/'inputs.json',{'schema':'ava-bench.public-inputs.v1','corpus_version':'0.5','files':files,'cases':entries})
