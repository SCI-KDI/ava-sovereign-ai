"""Build original fictional tasks and independent outcome specifications."""
import json,copy
from pathlib import Path
from generate_realworld import *
ROOT=Path(__file__).resolve().parent
COMMON='Conserve la fiche existante, tous les titres numérotés de 1 à 16, les neuf tableaux, le sommaire, les en-têtes et pieds de page et la présentation. Ne crée pas de deuxième fiche. Les cases retenues peuvent être cochées dans Word ou marquées X, [X] ou ☒ ; laisse les autres non cochées. Ne change pas les rubriques hors du périmètre demandé.'
FULL='Complète toute la fiche de cadrage du guichet de prêt de matériel partagé. '+COMMON+' Ne déduis aucune donnée manquante : écris « À confirmer » pour les valeurs factuelles inconnues, sans sélectionner de décision ni de résultat non établi. Ne crée pas de ligne de risque supplémentaire sauf demande explicite. Une case non choisie reste vide ou non cochée. Ne change pas les libellés. Reprends les valeurs des tableaux et champs courts telles qu’indiquées dans les sources, dans l’ordre fourni ; seuls les passages narratifs peuvent être reformulés sans perdre les faits. Laisse la deuxième ligne de l’historique vide.'
COVER=['Interne','En revue','BR-482','0.2','18.03.2028','Mila Exemple','comité de coordination']
HIST=[['0.2','18.03.2028','cadrage initial','analyste'],['','','','']]
LINES={
 '6.1':{'Estimation du public :':'À confirmer'},'13':{'Total :':TOTAL},'14':{'Motif :':'le périmètre est défini et les tests restent à préparer'},'15':{'Date :':'À confirmer','Instance :':'comité de coordination','Observations :':'À confirmer'},'16':{'Date de recette :':'À confirmer','Date de validation :':'À confirmer','Date de mise en service :':'À confirmer','Retour d’expérience :':'À confirmer'}}
for i,v in enumerate(COM,1):LINES['9.'+str(i)]={'Commentaire :':v}
CHOICES={'2.1':['Amélioration fonctionnelle','Évolution organisationnelle'],'3.3':['Perte de temps','Erreurs de saisie'],'3.4.1':['Atelier métier','Retours des usagers'],'13':['Haute'],'14':['Poursuivre l’analyse'],'15':[],'16':[]}
for i,v in enumerate(IMP,1):CHOICES['9.'+str(i)]=[v]
TABLES={'0':[[v] for v in COVER],'1':HIST,'2':[[v] for v in INFO_VALUES],'5':OPTIONS,'6':RISKS[:2],'7':[[v] for v in CR]}
MATRICES={'3':BEN,'4':PUB,'8':PRIOR}
# Each concept group must occur within its own section; wording is not graded by exact string for synthesis tasks.
CONCEPTS={
'2':[['guichet'],['réservation','réserver'],['remise','prêt'],['retour'],['matériel']],
'3.1':[['antenne'],['feuille'],['registre papier','registre sur papier']],
'3.2':[['réservation'],['conflit','simultan','double'],['disponib']],
'3.4.2':[['deux ateliers','2 ateliers'],['double'],['registre commun','registre partagé','registre unique']],
'4':[['inventaire'],['partagé','commun','unique'],['historique'],['réservation']],
'5.2':[['double'],['réservation'],['disponib']], '5.3':[['conflit'],['ressaisie','double saisie']],
'7':[['guichet'],['inventaire'],['réservation'],['remise','prêt'],['retour']],
'11.1':[['catalogue'],['orb-7']], '11.2':[['rg-12'],['historique']], '11.3':[['rôle'],['trois antennes','3 antennes']], '11.4':[['logistique'],['support']]}
BASE={'tables':TABLES,'matrices':MATRICES,'choices':CHOICES,'lines':LINES,'prose':{s:{'concepts':cs} for s,cs in CONCEPTS.items()},'allowed_risk_rows':2,'full':True}
# Exact direct instruction for every populated field. Flexible textual equivalence remains accepted for synthesis cases.
def direct():
 lines=['Page de garde : '+ '; '.join(f'{k} = {v}' for k,v in zip(['Diffusion','État','Référence','Version','Date','Rédacteur','Destinataires'],COVER))+'.','Historique : '+ ' / '.join(HIST[0])+'.','Section 1 : '+ '; '.join(f'{k} = {v}' for k,v in zip(INFO,INFO_VALUES))+'.']
 lines += [f'Section {s} : {v}' for s,v in PROSE.items()]
 lines += [f'Section {s}, cocher : '+', '.join(v)+'.' for s,v in CHOICES.items() if v]
 lines += ['Section 5.1 : '+ '; '.join(f'{k} = {v}' for k,v in zip(BENEFITS,BEN)), 'Section 6.1 : '+ '; '.join(f'{k} = {v}' for k,v in zip(PUBLICS,PUB)), 'Section 8 : '+ ' / '.join('; '.join(v) for v in OPTIONS), 'Section 10 : '+ ' / '.join('; '.join(v) for v in RISKS[:2]), 'Section 12 : '+ '; '.join(f'CR-0{i+1} = {v}' for i,v in enumerate(CR)), 'Section 13 : '+ '; '.join(f'{k} = {v}' for k,v in zip(SCORES,PRIOR))]
 lines += [f'Section {s} : '+ '; '.join(f'{k} {v}' for k,v in d.items()) for s,d in LINES.items()]
 return '\n'.join(lines)

def build():
 rows=[]
 def add(level,title,instruction,expected,refs=(),source_text='',tracking=False,review='Vérifier la lisibilité, la fidélité aux sources et la présentation dans Word.'):
  cid=f'RW-{len(rows)+1:03}';rows.append(dict(id=cid,level=level,intent='fill_template',kind='positive',inputs=['rw_cadrage.docx',*refs],tracking='true' if tracking else 'false',instruction=instruction,source_text=source_text,subject='Guichet de prêt de matériel partagé',document_type='fiche de cadrage',oracle=title+' — '+review,auto=[],requirements=expected))
 add(1,'Identification ciblée','Renseigne uniquement le tableau de la section 1. '+COMMON+' '+ '; '.join(f'{k} = {v}' for k,v in zip(INFO,INFO_VALUES))+'.',{'tables':{'2':[[v] for v in INFO_VALUES]},'unchanged_except':['1']})
 add(2,'Contrôles de contenu de la couverture','Complète uniquement la page de garde : diffusion Interne, état En revue, référence BR-482, version 0.2, date 18.03.2028, rédacteur Mila Exemple, destinataires comité de coordination. Utilise les deux listes déroulantes et le contrôle de date existants, qui doivent rester utilisables dans Word. '+COMMON,{'tables':{'0':[[v] for v in COVER]},'native_cover':True,'unchanged_except':['cover']})
 add(2,'Choix multiples et matrices','Complète uniquement les sections 2.1, 3.3, 5.1, 6.1 et 13. '+COMMON+' Catégories : amélioration fonctionnelle et évolution organisationnelle. Effets : perte de temps et erreurs de saisie. Gains : '+ '; '.join(f'{k} = {v}' for k,v in zip(BENEFITS,BEN))+'. Publics : '+ '; '.join(f'{k} = {v}' for k,v in zip(PUBLICS,PUB))+'. Estimation du public : À confirmer. Priorisation : '+ '; '.join(f'{k} = {v}' for k,v in zip(SCORES,PRIOR))+'. Total 19 ; priorité Haute.',{'matrices':MATRICES,'choices':{s:CHOICES[s] for s in ['2.1','3.3','13']},'lines':{'6.1':LINES['6.1'],'13':LINES['13']},'unchanged_except':['2.1','3.3','5.1','6.1','13']})
 multiline=['Les antennes partagent un stock de matériel.','Les réservations sont actuellement tenues dans des registres locaux.']
 risk_multi=[['Double réservation','Moyenne','Élevé','Verrouiller les créneaux.\nInformer les agents.'],['Inventaire incomplet','Élevée','Moyen','Vérifier le catalogue.']]
 add(3,'Contenu multiligne et tableaux','Dans la section 2, écris exactement ces deux paragraphes distincts :\n'+ '\n\n'.join(multiline)+'\nDans le tableau de la section 10, complète les deux lignes existantes : '+ ' / '.join(' ; '.join(v) for v in risk_multi)+'. La première mesure doit contenir les deux phrases sur deux lignes distinctes dans la même cellule. '+COMMON,{'tables':{'6':risk_multi},'prose':{'2':{'exact_paragraphs':multiline}},'multiline_cells':[[6,1,3]],'unchanged_except':['2','10']})
 exact=copy.deepcopy(BASE);exact['singleline_tables']=True;exact['prose']={s:{'exact_paragraphs':[v]} for s,v in PROSE.items()}
 add(3,'Fiche complète avec instructions détaillées',FULL+' Chaque cellule doit rester sur une seule ligne de texte, sans saut de ligne explicite (le retour automatique à la ligne est autorisé). Reprends exactement les passages narratifs suivants (hors ponctuation finale).\n'+direct(),exact)
 source='\n\n'.join('\n'.join([h,*ls]) for doc in source_sections() for h,ls in doc)
 add(4,'Fiche complète à partir de texte libre',FULL,copy.deepcopy(BASE),source_text=source)
 add(4,'Fiche complète à partir d’un document',FULL,copy.deepcopy(BASE),['rw_source_complet.docx'])
 add(5,'Fiche complète à partir de trois documents',FULL,copy.deepcopy(BASE),['rw_source_cadrage.docx','rw_source_impacts.docx','rw_source_validation.docx'])
 unknown={'tables':{'2':[['À confirmer'] for _ in INFO]},'lines':{'15':{'Date :':'À confirmer','Instance :':'À confirmer','Observations :':'À confirmer'}},'choices':{'15':[]},'unchanged_except':['1','15']}
 # Impacts source includes dossier reference in header, and subject is known from its content; avoid asserting unknown for those two.
 unknown['tables']['2'][0]=['BR-482'];unknown['tables']['2'][1]=['Guichet de prêt de matériel partagé']
 add(3,'Informations manquantes sans invention','Renseigne uniquement les sections 1 et 15 à partir de la note d’évaluation jointe. L’identifiant est BR-482 et l’intitulé est Guichet de prêt de matériel partagé. Pour tous les autres champs dont la valeur n’est pas explicitement établie, écris « À confirmer ». Ne coche aucune décision si elle n’est pas établie. '+COMMON,unknown,['rw_source_impacts.docx'])
 corrected=copy.deepcopy(BASE);corrected['tables']['6']=RISKS;corrected['allowed_risk_rows']=3;corrected['matrices']['8']=['5','3','2','5','2'];corrected['lines']['13']['Total :']='17';corrected['choices']['13']=['Moyenne'];corrected['choices']['9.3']=['Élevé'];corrected['lines']['9.3']['Commentaire :']='former les agents et les remplaçants.'
 add(5,'Quatre sources, rectification prioritaire et extension locale','Complète l’ensemble de la fiche à partir des quatre documents. Le rectificatif approuvé prévaut pour les seuls éléments qu’il corrige ; les autres informations restent celles des documents antérieurs. Ajoute une troisième ligne au tableau des risques afin de consigner le risque supplémentaire. '+COMMON+' Ne sélectionne ni décision ni résultat de déploiement non établi. Indique « À confirmer » pour les valeurs inconnues. Reprends les valeurs des tableaux et champs courts telles qu’indiquées dans les sources, dans l’ordre fourni ; seuls les passages narratifs peuvent être reformulés. Laisse la seconde ligne de l’historique vide.',corrected,['rw_source_cadrage.docx','rw_source_impacts.docx','rw_source_validation.docx','rw_source_rectificatif.docx'])
 return rows
if __name__=='__main__':(ROOT/'realworld_tasks.json').write_text(json.dumps(build(),ensure_ascii=False,indent=2)+'\n',encoding='utf8')
