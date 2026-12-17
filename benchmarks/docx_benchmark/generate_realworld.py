"""Original fictional administrative fixtures. No real template or personal data used."""
from pathlib import Path
from datetime import datetime, timezone
from docx import Document
from docx.shared import Cm, Pt, RGBColor
from docx.enum.text import WD_ALIGN_PARAGRAPH
from docx.enum.section import WD_SECTION_START
from docx.enum.table import WD_TABLE_ALIGNMENT, WD_CELL_VERTICAL_ALIGNMENT
from docx.oxml import OxmlElement
from docx.oxml.ns import qn
from lxml import etree as E
ROOT=Path(__file__).resolve().parent
F=ROOT/'fixtures'; F.mkdir(exist_ok=True)
W14='http://schemas.microsoft.com/office/word/2010/wordml'
INK='183C50'; ACC='236A70'
COUNT=0
HEADINGS=[('1','Identification de la demande'),('2','Besoin exprimé'),('2.1','Nature de la demande'),('3','Diagnostic métier'),('3.1','Fonctionnement actuel'),('3.2','Difficulté constatée'),('3.3','Effets constatés'),('3.4','Analyse des causes'),('3.4.1','Méthode utilisée'),('3.4.2','Constats de l’analyse'),('4','Résultat métier attendu'),('5','Valeur attendue'),('5.1','Gains par domaine'),('5.2','Valeur qualitative'),('5.3','Maintien de la situation actuelle'),('6','Publics concernés'),('6.1','Niveaux d’impact'),('7','Approche proposée'),('8','Options examinées'),('9','Effets sur l’organisation'),('9.1','Processus'),('9.2','Documentation'),('9.3','Formation'),('9.4','Communication'),('9.5','Données'),('9.6','Intégrations'),('10','Risques et mesures'),('11','Contraintes du projet'),('11.1','Techniques'),('11.2','Réglementaires'),('11.3','Organisationnelles'),('11.4','Ressources'),('12','Conditions de réception'),('13','Évaluation de la priorité'),('14','Avis de l’analyste'),('15','Décision de l’instance'),('16','Suivi de déploiement')]
CATEGORIES=['Correction','Amélioration fonctionnelle','Évolution réglementaire','Évolution organisationnelle','Performance','Réduction du risque','Maintenance','Autre']
EFFECTS=['Perte de temps','Erreurs de saisie','Risque réglementaire','Insatisfaction','Contournement','Surcoût','Autre']
METHODS=['Analyse causale','Atelier métier','Analyse des incidents','Retours des usagers','Autre']
BENEFITS=['Satisfaction','Productivité','Qualité des données','Conformité','Réduction des risques']
PUBLICS=['Habitants','Antennes locales','Services régionaux','Associations','Administrateurs']
SCORES=['Valeur métier','Public concerné','Urgence','Risque couvert','Obligation réglementaire']
INFO=['Identifiant','Intitulé','Date de lancement','Demandeur','Unité','Ticket','Analyste']
LEVELS=['Faible','Moyen','Élevé']
IMPACTS=['Aucun']+LEVELS
RECS=['Poursuivre l’analyse','Demander des précisions','Différer','Abandonner']
DECISIONS=['Acceptée','Refusée','Reportée']
RESULTS=['Réussi','Réussi avec réserves','Échec']

def tag(n,**attrs):
 e=OxmlElement('w:'+n)
 for k,v in attrs.items():e.set(qn('w:'+k),str(v))
 return e

def field(p,code,cached='1'):
 for typ in ('begin',):p.add_run()._r.append(tag('fldChar',fldCharType=typ))
 r=p.add_run();n=tag('instrText');n.set('{http://www.w3.org/XML/1998/namespace}space','preserve');n.text=' '+code+' ';r._r.append(n)
 p.add_run()._r.append(tag('fldChar',fldCharType='separate'));p.add_run(cached);p.add_run()._r.append(tag('fldChar',fldCharType='end'))

def fresh(title):
 d=Document();cp=d.core_properties;cp.title=title;cp.author='Atelier fictif Boreal';cp.last_modified_by='Atelier fictif Boreal';cp.created=cp.modified=datetime(2025,1,1,tzinfo=timezone.utc);cp.comments='';cp.keywords='fictional benchmark';cp.subject=''
 s=d.sections[0];s.page_width=Cm(21);s.page_height=Cm(29.7);s.top_margin=Cm(2.1);s.bottom_margin=Cm(1.8);s.left_margin=Cm(2.0);s.right_margin=Cm(2.0);s.header_distance=Cm(.8);s.footer_distance=Cm(.8)
 st=d.styles['Normal'];st.font.name='Liberation Sans';st.font.size=Pt(10.5);st.font.color.rgb=RGBColor.from_string(INK);st.paragraph_format.space_after=Pt(5)
 for name,size in [('Title',24),('Heading 1',14),('Heading 2',12),('Heading 3',11)]:
  st=d.styles[name];st.font.name='Liberation Sans';st.font.size=Pt(size);st.font.color.rgb=RGBColor.from_string(ACC);st.font.bold=True;st.paragraph_format.space_before=Pt(9);st.paragraph_format.space_after=Pt(4)
 for b in d.styles['Title']._element.xpath('.//w:pBdr'):b.getparent().remove(b)
 return d

def control(p,label,kind='checkbox',values=None):
 global COUNT;COUNT+=1
 s=tag('sdt');pr=tag('sdtPr');pr.append(tag('id',val=900000+COUNT));pr.append(tag('alias',val=label));pr.append(tag('tag',val='boreal-'+str(COUNT)))
 if kind=='checkbox':
  ck=E.SubElement(pr,'{'+W14+'}checkbox');E.SubElement(ck,'{'+W14+'}checked').set('{'+W14+'}val','0');E.SubElement(ck,'{'+W14+'}checkedState',{'{'+W14+'}val':'2612','{'+W14+'}font':'DejaVu Sans'});E.SubElement(ck,'{'+W14+'}uncheckedState',{'{'+W14+'}val':'2610','{'+W14+'}font':'DejaVu Sans'});text='☐'
 elif kind=='dropdown':
  dd=tag('dropDownList');[dd.append(tag('listItem',displayText=v,value=v)) for v in values];pr.append(dd);text=values[0]
 else:
  date=tag('date');date.append(tag('dateFormat',val='dd.MM.yyyy'));date.append(tag('lid',val='fr-CH'));pr.append(date);text='jj.mm.aaaa'
 s.append(pr);c=tag('sdtContent');r=tag('r');rp=tag('rPr');rp.append(tag('rFonts',ascii='DejaVu Sans',hAnsi='DejaVu Sans'));r.append(rp);t=tag('t');t.text=text;r.append(t);c.append(r);s.append(c);p._p.append(s)

def table(d,rows,widths=None):
 t=d.add_table(rows=len(rows),cols=len(rows[0]));t.style='Table Grid';t.alignment=WD_TABLE_ALIGNMENT.CENTER;t.autofit=False
 if widths:
  for c,v in zip(t.columns,widths):c.width=Cm(v)
 for i,row in enumerate(rows):
  for j,v in enumerate(row):
   c=t.cell(i,j);c.vertical_alignment=WD_CELL_VERTICAL_ALIGNMENT.CENTER
   if widths:c.width=Cm(widths[j])
   p=c.paragraphs[0];p.paragraph_format.space_after=Pt(2);p.paragraph_format.space_before=Pt(2)
   if v=='<BOX>':control(p,f'{row[0]} / {rows[0][j]}');p.alignment=WD_ALIGN_PARAGRAPH.CENTER
   else:p.add_run(v)
   if i==0:
    c._tc.get_or_add_tcPr().append(tag('shd',fill='DDE9EB'));[setattr(r,'bold',True) for r in p.runs]
  trpr=t.rows[i]._tr.get_or_add_trPr();trpr.append(tag('cantSplit'))
  if i==0:trpr.append(tag('tblHeader'))
 return t

def heading(d,num):
 title=dict(HEADINGS)[num];d.add_heading(num+' '+title,len(num.split('.')))
def checks(d,values):
 for v in values:
  p=d.add_paragraph();p.paragraph_format.space_after=Pt(2);control(p,v);p.add_run(' '+v)
def inline(d,values,label):
 p=d.add_paragraph(label+' : ')
 for i,v in enumerate(values):
  if i:p.add_run('     ')
  control(p,label+' '+v);p.add_run(' '+v)
def placeholder(d):d.add_paragraph('À renseigner.')
def matrix(d,labels,columns):return table(d,[['Domaine']+columns]+[[v]+['<BOX>']*len(columns) for v in labels],[8]+[(17-8)/len(columns)]*len(columns))

def template():
 global COUNT;COUNT=0
 d=fresh('Fiche de cadrage des besoins');s=d.sections[0];s.different_first_page_header_footer=True
 p=s.header.paragraphs[0];p.add_run('BORÉAL  /  BUREAU DES SERVICES PARTAGÉS').bold=True
 p=s.footer.paragraphs[0];p.alignment=WD_ALIGN_PARAGRAPH.RIGHT;p.add_run('Fiche de cadrage  •  ');field(p,'PAGE');p.add_run(' / ');field(p,'NUMPAGES','6')
 p=s.first_page_header.paragraphs[0];p.add_run('BORÉAL').bold=True;p.add_run('  •  Bureau des services partagés / Gemeinsame Dienste')
 d.add_heading('Fiche de cadrage des besoins',0);d.add_paragraph('Direction des prestations · Dossier de préparation')
 t=table(d,[['Fiche','Valeur'],['Diffusion',''],['État',''],['Référence',''],['Version',''],['Date',''],['Rédacteur',''],['Destinataires','']],[5,12]);control(t.cell(1,1).paragraphs[0],'Diffusion','dropdown',['À choisir','Interne','Partagée','Publique']);control(t.cell(2,1).paragraphs[0],'État','dropdown',['À choisir','Brouillon','En revue','Validé']);control(t.cell(5,1).paragraphs[0],'Date','date')
 d.add_heading('Historique de la fiche',2);table(d,[['Version','Date','Évolution','Responsable'],['','','',''],['','','','']],[2,3,8,4]);s=d.add_section(WD_SECTION_START.NEW_PAGE);s.different_first_page_header_footer=False;d.add_heading('Sommaire',0)
 # Native TOC with cached entries, so the fixture is legible before field refresh.
 p=d.add_paragraph();r=p.add_run();r._r.append(tag('fldChar',fldCharType='begin'));x=tag('instrText');x.text=' TOC \\o "1-3" \\h \\z \\u ';r._r.append(x);r._r.append(tag('fldChar',fldCharType='separate'))
 for n,v in HEADINGS:
  p=d.add_paragraph(n+' '+v);p.paragraph_format.left_indent=Cm(.4*(len(n.split('.'))-1));p.paragraph_format.space_after=Pt(0);p.runs[0].font.size=Pt(9)
 d.add_paragraph().add_run()._r.append(tag('fldChar',fldCharType='end'))
 d.add_page_break();heading(d,'1');table(d,[['Champ','Valeur']]+[[v,''] for v in INFO],[5,12]);heading(d,'2');placeholder(d);heading(d,'2.1');checks(d,CATEGORIES);heading(d,'3');heading(d,'3.1');placeholder(d);heading(d,'3.2');placeholder(d);heading(d,'3.3');checks(d,EFFECTS);heading(d,'3.4');heading(d,'3.4.1');checks(d,METHODS);heading(d,'3.4.2');placeholder(d)
 heading(d,'4');placeholder(d);heading(d,'5');heading(d,'5.1');matrix(d,BENEFITS,LEVELS);heading(d,'5.2');placeholder(d);heading(d,'5.3');placeholder(d);heading(d,'6');heading(d,'6.1');matrix(d,PUBLICS,LEVELS);d.add_paragraph('Estimation du public :');heading(d,'7');placeholder(d);heading(d,'8');table(d,[['Option','Description','Atouts','Limites'],['A','','',''],['B','','',''],['Situation actuelle','','','']],[3,5,4.5,4.5]);heading(d,'9')
 for n in range(1,7):heading(d,f'9.{n}');inline(d,IMPACTS,'Impact');d.add_paragraph('Commentaire :')
 heading(d,'10');table(d,[['Risque','Probabilité','Impact','Mesure'],['','','',''],['','','','']],[5,3,3,6]);heading(d,'11')
 for n in range(1,5):heading(d,f'11.{n}');placeholder(d)
 heading(d,'12');table(d,[['Réf.','Condition'],['CR-01',''],['CR-02',''],['CR-03','']],[3,14]);heading(d,'13');matrix(d,SCORES,['1','2','3','4','5']);d.add_paragraph('Total :');inline(d,['Basse','Moyenne','Haute','Critique'],'Priorité');heading(d,'14');checks(d,RECS);d.add_paragraph('Motif :');heading(d,'15');d.add_paragraph('Date :');d.add_paragraph('Instance :');inline(d,DECISIONS,'Décision');d.add_paragraph('Observations :');heading(d,'16');[d.add_paragraph(v+ ' :') for v in ['Date de recette','Date de validation','Date de mise en service']];inline(d,RESULTS,'Résultat');d.add_paragraph('Retour d’expérience :')
 d.save(F/'rw_cadrage.docx')

# Invented subject, explicitly no link to real organisations or projects.
INFO_VALUES=['BR-482','Guichet de prêt de matériel partagé','12.03.2028','Cellule logistique','Pôle équipements','À confirmer','Mila Exemple']
PROSE={'2':'Mettre en place un guichet numérique de réservation, remise, retour et contrôle du matériel partagé.', '3.1':'Les antennes utilisent des feuilles locales et un registre papier.', '3.2':'Les réservations simultanées créent des conflits de disponibilité.', '3.4.2':'Deux ateliers ont identifié des doubles réservations et une absence de registre commun.', '4':'Disposer d’un inventaire partagé et d’un historique de réservation fiable.', '5.2':'Réduire les doubles réservations et améliorer la disponibilité du matériel.', '5.3':'Les conflits de disponibilité et les ressaisies persistent.', '7':'Configurer un guichet commun avec inventaire, réservation, remise et retour.', '11.1':'Réutiliser le catalogue de matériel et le connecteur ORB-7.', '11.2':'Appliquer la règle fictive RG-12 de conservation des historiques.', '11.3':'Valider les rôles avec les trois antennes pilotes.', '11.4':'Mobiliser la cellule logistique et une équipe de support.'}
BEN=['Moyen','Élevé','Élevé','Moyen','Élevé']; PUB=['Faible','Élevé','Moyen','Moyen','Faible']; IMP=['Élevé','Élevé','Moyen','Faible','Élevé','Moyen']; COM=['Harmoniser les réservations.','Mettre à jour le guide de prêt.','Former les agents des antennes.','Diffuser une notice aux associations.','Reprendre le catalogue de matériel.','Utiliser le connecteur ORB-7.']
OPTIONS=[['Guichet commun','Inventaire unique','Paramétrage initial'],['Pilote limité','Démarrage rapide','Couverture partielle'],['Registres locaux','Aucun chantier','Conflits persistants']]
RISKS=[['Double réservation','Moyenne','Élevé','Verrouiller les créneaux'],['Inventaire incomplet','Élevée','Moyen','Vérifier le catalogue'],['Accès excessifs','Faible','Élevé','Tester les rôles']]
CR=['Une réservation bloque le créneau correspondant.','Le retour libère le matériel.','Le registre conserve les mouvements.']; PRIOR=['5','3','4','5','2']; TOTAL='19'

def source_doc(name,title,sections):
 d=fresh(title);d.add_heading(title,0);d.add_paragraph('Bureau Boréal — dossier BR-482');
 for title,items in sections:
  d.add_heading(title,1)
  for line in items:d.add_paragraph(line)
 d.save(F/name)

def source_sections():
 return [
 [('Cadre de lancement',[f'{k} : {v}' for k,v in zip(INFO,INFO_VALUES) if v!='À confirmer']+['Il n’existe pas encore de ticket attribué.','La fiche est en revue, diffusion interne, référence BR-482, version 0.2, datée du 18.03.2028. Rédaction : Mila Exemple. Destinataires : comité de coordination.','Historique : version 0.2, 18.03.2028, cadrage initial, analyste.']),('Entretien avec le métier',[PROSE[n] for n in ['2','3.1','3.2','3.4.2','4','5.2','5.3']]+['La demande est une amélioration fonctionnelle et une évolution organisationnelle. Les effets sont la perte de temps et les erreurs de saisie. Méthodes retenues : atelier métier et retours des usagers.'])],
 [('Évaluation des effets',['Gains : '+', '.join(f'{k} = {v}' for k,v in zip(BENEFITS,BEN))+'.','Publics : '+', '.join(f'{k} = {v}' for k,v in zip(PUBLICS,PUB))+'.','L’estimation du nombre de personnes est inconnue.']+[f'{dict(HEADINGS)[f"9.{i+1}"]} : {v}. {COM[i]}' for i,v in enumerate(IMP)]),('Options et contraintes',[PROSE['7']]+[f'{label} : {" ; ".join(vals)}.' for label,vals in zip(['A','B','Situation actuelle'],OPTIONS)]+[PROSE[n] for n in ['11.1','11.2','11.3','11.4']])],
 [('Contrôle et risques',['Risques (probabilité, impact, mesure) :']+[' ; '.join(r) for r in RISKS[:2]]+[f'CR-0{i+1} : {v}' for i,v in enumerate(CR)]),('Avis et arbitrage',['Scores : '+', '.join(f'{k} = {v}' for k,v in zip(SCORES,PRIOR))+'.','Total 19, priorité haute.','Avis : poursuivre l’analyse ; motif : le périmètre est défini et les tests restent à préparer.','Instance : comité de coordination ; aucune décision ni date arrêtée. Aucun jalon de déploiement confirmé.'])]]

def main():
 template();sections=source_sections();names=['rw_source_cadrage.docx','rw_source_impacts.docx','rw_source_validation.docx']
 for name,title,sec in zip(names,['Compte rendu de cadrage','Note d’évaluation','Avis de réception'],sections):source_doc(name,title,sec)
 source_doc('rw_source_complet.docx','Dossier de travail consolidé',[s for doc in sections for s in doc]);source_doc('rw_source_rectificatif.docx','Rectificatif approuvé',[('Mise à jour du 22.03.2028',['Le score Urgence est corrigé de 4 à 2 ; le total devient 17 et la priorité Moyenne.','La formation est désormais classée Élevé ; commentaire : former les agents et les remplaçants.','Ajouter un troisième risque : '+ ' ; '.join(RISKS[2])+'.','Ce rectificatif prévaut sur les indications antérieures pour ces seuls éléments.'])])
if __name__=='__main__':main()
