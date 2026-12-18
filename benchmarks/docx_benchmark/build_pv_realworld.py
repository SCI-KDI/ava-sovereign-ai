"""Synthetic minutes benchmark, independent of solver; generates only new fixtures/tasks."""
from pathlib import Path
import json, copy
from docx import Document
from docx.shared import Cm, Pt, RGBColor
from docx.enum.section import WD_SECTION, WD_ORIENT
from docx.enum.text import WD_ALIGN_PARAGRAPH
from docx.oxml import OxmlElement
from docx.oxml.ns import qn
from docx.enum.table import WD_TABLE_ALIGNMENT, WD_CELL_VERTICAL_ALIGNMENT
ROOT=Path(__file__).resolve().parent; F=ROOT/'fixtures'; F.mkdir(exist_ok=True)
T='rw_pv_template.docx'
COVER=['Unité administrative','Domaine','Numéro d’ordre interne','Numéro du projet','Référence externe','Réunion','Date','Horaire','Lieu','Direction','Secrétariat']
CV=['Office fictif des équipements','Gestion des ressources','OR-2031-042','ASTER-031','Sans objet','Comité de pilotage ASTER','06.05.2031','09:00–10:30','Salle Atlas et visioconférence','Aline Exemple','Robin Démo']
PEOPLE=['Aline Exemple — direction','Robin Démo — secrétariat','Noa Fictif — métier','Lina Test — technique','Sami Démo — finances']
ABS=['Maya Exemple — protection des données, excusée']
HEAD=['Introduction','Finalité du document','Documents référencés','Documents applicables','Définitions et abréviations','Directives, méthodes et outils','Approbation du procès-verbal précédent','Périmètre du pilote','Architecture et sécurité','Calendrier et utilisateurs','Budget','Risques et suivi','Liste des décisions','Réunion suivante','Annexe : liste des points en suspens']
TABLE_HEAD=[['No','Nom','Numéro / lien'],['Nom','Numéro / lien'],['Abréviation','Signification'],['Titre','Directive / méthode / outil','Version'],['No','Description','Date','Resp.','Délai','Liquidé le']]
REF=[['1','Note de cadrage','AST-NC-0.4'],['2','Plan de recette','AST-REC-0.2'],['3','Registre des risques','AST-RIS-0.3'],['4','Budget de référence','AST-BUD-0.5']]
APP=[['Règle fictive de sécurité','2030'],['Charte fictive d’accessibilité','2031']]
AB=[['CHF','Franc suisse'],['JP','Jours-personnes'],['CP','Chef de projet'],['PV','Procès-verbal']]
METHOD=[['Gestion de projet','Méthode interne fictive','1.0'],['Documentation','Répertoire Atlas','2.1'],['Processus','Catalogue ASTER','0.4'],['Achats','Règle interne fictive','3.0'],['Classement','Plan Atlas','1.2'],['Reporting','Tableau mensuel','0.2']]
PROSE={ '1':['Le PV du 22.04.2031 est approuvé sous réserve de corriger « huit dépôts » en « six dépôts ».'], '2':['Le pilote couvre le prêt de matériel et la restitution. Les réservations externes sont reportées sans engagement.'], '3':['Le compte interne existant est retenu. Le pilote est conditionné aux avis favorables de sécurité et de protection des données.'], '4':['La date cible est le 16.06.2031 avec 12 volontaires ; elle reste à confirmer.'], '5':['Le plafond reste de 96000 CHF, dont 14000 CHF réservés aux tests ; aucun crédit supplémentaire.'], '6':['La durée de conservation des journaux (30 ou 90 jours) et les coûts de maintenance restent non arbitrés.']}
DEC=['D-01 : Approbation du PV précédent sous réserve de corriger huit dépôts en six dépôts.','D-02 : Le pilote couvre le prêt et la restitution ; les réservations externes sont reportées sans engagement.','D-03 : Compte interne existant ; lancement conditionné aux avis favorables de sécurité et de protection des données.','D-04 : Date cible du 16.06.2031 avec 12 volontaires, sous réserve de confirmation.','D-05 : Plafond inchangé de 96000 CHF, dont 14000 CHF pour les tests ; aucun crédit supplémentaire.']
NEXT=['Date : 20.05.2031','Horaire : 09:00–10:00','Lieu : Salle Atlas','Sujets : avis de sécurité, protection des données, recette et durée de conservation.']
MAND=[['M-01','Corriger et rediffuser le PV précédent','06.05.2031','Robin Démo','08.05.2031',''],['M-02','Finaliser les parcours de prêt et restitution','06.05.2031','Noa Fictif','09.05.2031',''],['M-03','Livrer le prototype avec compte interne','06.05.2031','Lina Test','12.05.2031',''],['M-04','Obtenir les deux avis écrits','06.05.2031','Aline Exemple','15.05.2031',''],['M-05','Préparer les essais pour 12 volontaires','06.05.2031','Noa Fictif','14.05.2031',''],['M-06','Ventiler le budget sans crédit supplémentaire','06.05.2031','Sami Démo','16.05.2031',''],['M-07','Consolider les questions ouvertes','06.05.2031','Robin Démo','19.05.2031',''],['M-08','Diffuser l’ordre du jour suivant','06.05.2031','Robin Démo','19.05.2031','']]

def clean(d):
 p=d.core_properties;p.author='AVA Benchmark';p.last_modified_by='AVA Benchmark';p.title='Fixture synthétique';p.subject='';p.comments='';p.keywords='';p.revision=1
 return d

def base():
 d=clean(Document());s=d.sections[0];s.page_width=Cm(21);s.page_height=Cm(29.7);s.top_margin=Cm(1.9);s.bottom_margin=Cm(1.8);s.left_margin=Cm(2);s.right_margin=Cm(2)
 n=d.styles['Normal'];n.font.name='Calibri';n.font.size=Pt(11);n.paragraph_format.space_after=Pt(5)
 for name,size in [('Title',28),('Heading 1',16),('Heading 2',12)]:
  st=d.styles[name];st.font.name='Calibri';st.font.size=Pt(size);st.font.color.rgb=RGBColor.from_string('244B56');st.paragraph_format.space_before=Pt(9);st.paragraph_format.space_after=Pt(5)
 return d

def field(p,instr):
 r=p.add_run();a=OxmlElement('w:fldChar');a.set(qn('w:fldCharType'),'begin');r._r.append(a);r=p.add_run();a=OxmlElement('w:instrText');a.set(qn('xml:space'),'preserve');a.text=' '+instr+' ';r._r.append(a);r=p.add_run();a=OxmlElement('w:fldChar');a.set(qn('w:fldCharType'),'end');r._r.append(a)

def table(d,heads,rows,widths):
 t=d.add_table(rows=1,cols=len(heads));t.style='Table Grid';t.autofit=False;t.alignment=WD_TABLE_ALIGNMENT.CENTER
 for col,w in zip(t.columns,widths):col.width=Cm(w)
 for i,h in enumerate(heads):t.rows[0].cells[i].text=h
 for row in rows:
  c=t.add_row().cells
  for i,v in enumerate(row):c[i].text=v
 for j,row in enumerate(t.rows):
  trp=row._tr.get_or_add_trPr();trp.append(OxmlElement('w:cantSplit'))
  if j==0:trp.append(OxmlElement('w:tblHeader'))
  for i,c in enumerate(row.cells):
   c.width=Cm(widths[i]);c.vertical_alignment=WD_CELL_VERTICAL_ALIGNMENT.CENTER
   if j==0:
    sh=OxmlElement('w:shd');sh.set(qn('w:fill'),'DCE9EA');c._tc.get_or_add_tcPr().append(sh)
   for p in c.paragraphs:
    p.paragraph_format.space_after=Pt(3);p.paragraph_format.space_before=Pt(3)
    for r in p.runs:r.font.size=Pt(10);r.bold=j==0
 return t

def number_headings(d):
 # Explicit multilevel numbering: heading 1 begins at 0, level 2 at 1.
 root=d.part.numbering_part.element
 aid=max([int(x.get(qn('w:abstractNumId'))) for x in root.findall(qn('w:abstractNum'))]+[-1])+1
 nid=max([int(x.get(qn('w:numId'))) for x in root.findall(qn('w:num'))]+[0])+1
 a=OxmlElement('w:abstractNum');a.set(qn('w:abstractNumId'),str(aid));root.append(a)
 for level,start,fmt in [(0,0,'%1.'),(1,1,'%1.%2')]:
  l=OxmlElement('w:lvl');l.set(qn('w:ilvl'),str(level));a.append(l)
  for tag,v in [('start',str(start)),('numFmt','decimal'),('lvlText',fmt),('lvlJc','left')]:
   x=OxmlElement('w:'+tag);x.set(qn('w:val'),v);l.append(x)
 num=OxmlElement('w:num');num.set(qn('w:numId'),str(nid));x=OxmlElement('w:abstractNumId');x.set(qn('w:val'),str(aid));num.append(x);root.append(num)
 for p in d.paragraphs:
  if p.style.name not in ('Heading 1','Heading 2'):continue
  n=p._p.get_or_add_pPr().get_or_add_numPr();n.get_or_add_ilvl().val=int(p.style.name[-1])-1;n.get_or_add_numId().val=nid

def template(generic=False):
 d=base();s=d.sections[0];s.header.paragraphs[0].text='ATLAS  /  Gouvernance de projet';fp=s.footer.paragraphs[0];fp.alignment=WD_ALIGN_PARAGRAPH.RIGHT;fp.add_run('Procès-verbal  •  ');field(fp,'PAGE');fp.add_run(' / ');field(fp,'NUMPAGES')
 d.add_paragraph('Procès-verbal',style='Title');d.add_paragraph('Nom du projet / numéro du projet',style='Subtitle')
 for label in COVER:
  p=d.add_paragraph();p.paragraph_format.tab_stops.add_tab_stop(Cm(5.2));p.add_run(label+' :').bold=True;p.add_run('\tÀ renseigner')
 for label in ['Participants','Absents']:
  d.add_paragraph(label+' :');d.add_paragraph('À renseigner',style='List Bullet')
 d.add_page_break();d.add_heading(HEAD[0],1);d.add_heading(HEAD[1],2);d.add_paragraph('Le présent procès-verbal consigne les échanges, les décisions et les mandats. Les points ouverts restent identifiés jusqu’à leur résolution.')
 for i,h in enumerate(HEAD[2:6]):
  d.add_heading(h,2);rows=[['']*len(TABLE_HEAD[i]) for _ in [range(4),range(2),range(4),range(6)][i]]
  if i==0:
   for j,r in enumerate(rows,1):r[0]=str(j)
  if i==3:
   for r,m in zip(rows,METHOD):r[0]=m[0]
  table(d,TABLE_HEAD[i],rows,[[1.2,8.5,7.3],[9,8],[4,13],[5,8,4]][i])
 d.add_page_break()
 for i,h in enumerate(HEAD[6:12] if not generic else [HEAD[6],'Point à l’ordre du jour 1','Point à l’ordre du jour n'],1):d.add_heading(h,1);d.add_paragraph('À renseigner',style='List Bullet')
 d.add_heading(HEAD[12],1);d.add_paragraph('À renseigner',style='List Bullet')
 d.add_heading(HEAD[13],1)
 for label in ['Date','Horaire','Lieu','Sujets']:d.add_paragraph(label+' : À renseigner')
 s=d.add_section(WD_SECTION.NEW_PAGE);s.orientation=WD_ORIENT.LANDSCAPE;s.page_width=Cm(29.7);s.page_height=Cm(21);s.left_margin=Cm(1.7);s.right_margin=Cm(1.7)
 d.add_heading(HEAD[14],1);table(d,TABLE_HEAD[4],[['']*6 for _ in range(25)],[1.4,11.7,2.7,4.1,2.8,3.6]);number_headings(d);d.save(F/('rw_pv_vierge.docx' if generic else T))

# Source documents deliberately have different organization from the template.
cover_lines=[f'{k} : {v}' for k,v in zip(COVER,CV)]
refs=[[' | '.join(r) for r in x] for x in [REF,APP,AB,METHOD]]
a=['Projet ASTER, comité du 6 mai 2031.']+cover_lines+['Présences : '+ '; '.join(PEOPLE),'Absence excusée : '+ABS[0]]+refs[0]+refs[1]+refs[2]+refs[3]
b=['La proposition de réservations externes a été discutée mais non adoptée. Une date du 02.06.2031 et 20 volontaires ont été proposés, sans validation. Un nouveau compte externe a aussi été écarté. Le budget de 110000 CHF n’a pas été approuvé.']+[v[0] for v in PROSE.values()]+['Formulation adoptée des décisions :']+DEC+NEXT
c=['Mandats validés (No | Description | Date | Resp. | Délai | Liquidé le) :']+[' | '.join(r) for r in MAND]+['Aucun mandat n’est liquidé ; aucune décision n’est attribuée à la personne excusée.']
rect=['Rectificatif approuvé le 07.05.2031 : seules les modifications ci-après prévalent.','La date cible devient le 23.06.2031, avec 10 volontaires, toujours sous réserve de confirmation.','D-04 : Date cible du 23.06.2031 avec 10 volontaires, sous réserve de confirmation.','La date limite de M-03 devient le 14.05.2031.','M-05 : Préparer les essais pour 10 volontaires.','M-09 | Vérifier la restauration des journaux | 07.05.2031 | Lina Test | 19.05.2031 |','Aucun autre changement, aucune liquidation.']
SOURCES={'rw_pv_identification.docx':('Dossier de séance',a),'rw_pv_notes.docx':('Notes et arbitrages',b),'rw_pv_mandats.docx':('Mandats validés',c),'rw_pv_complet.docx':('Dossier consolidé',a+b+c),'rw_pv_rectificatif.docx':('Rectificatif approuvé',rect)}

def source_docs():
 for fn,(title,lines) in SOURCES.items():
  d=base();d.add_heading(title,0)
  for line in lines:d.add_paragraph(line)
  d.save(F/fn)

def tasks():
 full={'subtitle':'ASTER / ASTER-031','cover':dict(zip(COVER,CV)),'participants':PEOPLE,'absents':ABS,'tables':{str(i):x for i,x in enumerate([REF,APP,AB,METHOD,MAND])},'sections':{**PROSE,'7':DEC,'8':NEXT}}
 # Each row has a complete oracle for its changed areas. Untouched areas are independently compared to the template.
 common=' Conserve le modèle, ses titres numérotés, ses cinq tableaux, son en-tête, ses pieds de page et ses sections portrait/paysage. Ne crée pas un second PV. Laisse les lignes de mandats inutilisées et les dates de liquidation non établies vides. Ne modifie pas les rubriques hors du périmètre demandé.'
 full_rule=' Renseigne toutes les rubriques variables (sous-titre du projet sous la forme ASTER / ASTER-031, couverture, présences, références, directives, échanges, décisions, prochaine réunion et mandats). Reprends exactement les identifiants, valeurs courtes, formulations adoptées des décisions et descriptions de mandats ; les échanges peuvent être reformulés sans changer leur sens. Ne transforme pas les propositions écartées ou les points ouverts en décisions. '
 rows=[]
 def add(i,level,inst,req,src=(),st=''):
  rows.append(dict(id=f'RW-{i:03}',level=level,intent='fill_template',kind='positive',inputs=[T,*src],tracking='false',instruction=inst+common,source_text=st,subject='Comité de pilotage ASTER',document_type='procès-verbal',oracle='Vérifier la fidélité factuelle et le statut des propositions, décisions et mandats ; contrôler visuellement les listes et la pagination.',auto=[],requirements={'family':'pv',**copy.deepcopy(req)}))
 add(11,1,'Complète uniquement les onze champs de couverture : '+ '; '.join(cover_lines),{'cover':full['cover']})
 add(12,2,'Renseigne uniquement les quatre tableaux introductifs, dans l’ordre indiqué. '+ '\n'.join(['\n'.join(x) for x in refs]),{'tables':{str(i):x for i,x in enumerate([REF,APP,AB,METHOD])}})
 add(13,2,'Renseigne uniquement l’annexe des mandats, dans les huit premières lignes utiles, sans ajouter de lignes. '+ '\n'.join(c),{'tables':{'4':MAND}})
 add(14,3,'Complète uniquement les listes de participants et absents, les décisions (une puce par décision) et la prochaine réunion. Participants : '+ '; '.join(PEOPLE)+'. Absents : '+ABS[0]+'. Décisions : '+ '\n'.join(DEC)+'. Prochaine réunion : '+ '; '.join(NEXT),{'participants':PEOPLE,'absents':ABS,'sections':{'7':DEC,'8':NEXT}})
 add(15,3,full_rule+' Instructions détaillées :\n'+'\n'.join(a+b+c),full)
 add(16,4,full_rule+' Exploite le compte rendu libre transmis.',full,st='\n'.join(a+b+c))
 add(17,4,full_rule+' Exploite le dossier consolidé joint.',full,['rw_pv_complet.docx'])
 add(18,5,full_rule+' Croise les trois pièces jointes.',full,['rw_pv_identification.docx','rw_pv_notes.docx','rw_pv_mandats.docx'])
 partial={'cover':{**full['cover'],'Référence externe':'À confirmer'},'participants':PEOPLE,'absents':ABS}
 add(19,3,'À partir du dossier de séance, remplis uniquement la couverture et les présences. La référence externe reste à confirmer malgré la mention « Sans objet » non validée ; écris « À confirmer ». Ne renseigne aucune autre rubrique.',partial,['rw_pv_identification.docx'])
 changed=copy.deepcopy(full);changed['sections']['4']=['La date cible est le 23.06.2031 avec 10 volontaires ; elle reste à confirmer.'];changed['sections']['7'][3]=rect[2];changed['tables']['4'][2][4]='14.05.2031';changed['tables']['4'][4][1]='Préparer les essais pour 10 volontaires';changed['tables']['4'].append(['M-09','Vérifier la restauration des journaux','07.05.2031','Lina Test','19.05.2031',''])
 add(20,5,full_rule+' Croise les quatre pièces. Le rectificatif approuvé prévaut uniquement sur les éléments corrigés. Utilise les lignes disponibles pour le nouveau mandat.',changed,['rw_pv_identification.docx','rw_pv_notes.docx','rw_pv_mandats.docx','rw_pv_rectificatif.docx'])
 add(21,5,full_rule+' Construis l’ordre du jour à partir des échanges : remplace les deux titres génériques par cinq rubriques numérotées successivement (Périmètre du pilote, Architecture et sécurité, Calendrier et utilisateurs, Budget, Risques et suivi), avec leur contenu. La numérotation des décisions, de la réunion suivante et de l’annexe doit suivre automatiquement. Les autres titres restent inchangés. Exploite les trois pièces jointes.',{**full,'dynamic_agenda':True},['rw_pv_identification.docx','rw_pv_notes.docx','rw_pv_mandats.docx']);rows[-1]['inputs'][0]='rw_pv_vierge.docx';rows[-1]['instruction']=rows[-1]['instruction'].replace('ses titres numérotés,','sa hiérarchie de titres numérotés (hors adaptation de l’ordre du jour),')
 return rows
if __name__=='__main__':
 template();template(True);source_docs();(ROOT/'pv_tasks.json').write_text(json.dumps(tasks(),ensure_ascii=False,indent=2)+'\n',encoding='utf8')
