"""Synthetic administrative task fixtures. Run only to intentionally regenerate a corpus."""
from pathlib import Path
from docx import Document
from docx.shared import Cm, Pt, RGBColor
from docx.enum.style import WD_STYLE_TYPE
from docx.enum.text import WD_ALIGN_PARAGRAPH
from docx.oxml import OxmlElement
from docx.oxml.ns import qn
from datetime import datetime, timezone
ROOT=Path(__file__).resolve().parent
F=ROOT/'fixtures'
TOPICS=[('Accueil','orientation des demandes','guichets de proximité'),('Courrier','distribution des courriers','unités destinataires'),('Archives','classement des dossiers','fonds administratifs'),('Finances','contrôle des pièces','services comptables'),('Formation','inscription aux ateliers','équipes de formation'),('Mobilité','suivi des autorisations','agents de terrain'),('Logistique','inventaire des équipements','responsables de sites'),('Sécurité','revue des accès','référents de sécurité'),('Numérique','traitement des incidents','équipes techniques'),('Communication','diffusion des avis','communes partenaires'),('Qualité','traitement des écarts','responsables qualité'),('Évaluation','suivi des indicateurs','comité de pilotage')]
def base(d):
 s=d.sections[0];s.page_width=Cm(21);s.page_height=Cm(29.7);s.left_margin=s.right_margin=Cm(2.3);s.top_margin=Cm(2.2);s.bottom_margin=Cm(2.0)
 c=d.core_properties;c.author='Corpus fictif AVA';c.last_modified_by='Corpus fictif AVA';c.title='Corpus administratif synthétique';c.created=c.modified=datetime(2026,1,1,tzinfo=timezone.utc)
 d.styles['Normal'].font.name='Liberation Sans';d.styles['Normal'].font.size=Pt(11)
 d.styles['Normal'].paragraph_format.space_after=Pt(7)
 return d
def sty(d,name,font,size,color,bold=False,base_style='Normal'):
 s=d.styles.add_style(name,WD_STYLE_TYPE.PARAGRAPH);s.base_style=d.styles[base_style];s.font.name=font;s.font.size=Pt(size);s.font.color.rgb=RGBColor.from_string(color);s.font.bold=bold;s.paragraph_format.space_after=Pt(8);return s
def table(d,rows):
 t=d.add_table(rows=0,cols=len(rows[0]));t.style='Table Grid'
 for j,row in enumerate(rows):
  cells=t.add_row().cells
  for c,v in zip(cells,row):
   c.text=str(v)
   if j==0:
    for r in c.paragraphs[0].runs:r.bold=True
 return t
def field(p,code):
 r=p.add_run();a=OxmlElement('w:fldSimple');a.set(qn('w:instr'),code);r._r.addnext(a)
def furniture(d,h,f):
 d.sections[0].header.paragraphs[0].text=h
 p=d.sections[0].footer.paragraphs[0];p.text=f+'  |  ';field(p,'PAGE');p.alignment=WD_ALIGN_PARAGRAPH.RIGHT

def dossier():
 d=base(Document());sty(d,'Fiche - titre','Liberation Sans',16,'264653',True,'Heading 1');sty(d,'Dossier - titre','Liberation Sans',24,'264653',True,'Title');sty(d,'Fiche - corps','Liberation Sans',11,'202020')
 furniture(d,'DIRECTION DES SERVICES — DOSSIER INTERNE','Suivi des services — édition de travail')
 d.add_paragraph('Dossier de suivi des services 2026',style='Dossier - titre')
 for i,(topic,act,group) in enumerate(TOPICS,1):
  p=d.add_paragraph(f'Fiche {i:02d} — {topic}',style='Fiche - titre');p.paragraph_format.page_break_before=i>1
  texts=[f'Objet. La fiche présente le suivi de {act} pour les {group}. Les données sont arrêtées à la fin de la période de contrôle. Le périmètre couvre les dossiers inscrits dans le registre du service, indépendamment de leur canal de réception. Les demandes hors périmètre sont consignées séparément et ne sont pas comprises dans les indicateurs.',
   f'Organisation. Le responsable de la fiche vérifie la complétude des pièces avant attribution. Les {group} signalent les anomalies au point de coordination. Chaque dossier conserve une référence unique, un état de traitement et la date de sa dernière mise à jour. Une pièce manquante doit être signalée sans modifier les valeurs déjà validées.',
   'Délai applicable : 15 jours ouvrables.','Rappel historique : le délai de réponse était de 15 jours ouvrables en 2025.',
   f'Contrôle. Pour {act}, le service distingue les dossiers reçus des dossiers clos. Les valeurs du tableau proviennent du registre de la période. Une clôture ne peut être comptée qu’une fois. Les dossiers en attente demeurent ouverts jusqu’à la validation des justificatifs. Le tableau sert de référence pour la revue trimestrielle.',
   f'Suites. Les {group} examinent les dossiers en attente et documentent les écarts significatifs. Le responsable conserve les décisions antérieures et prépare un relevé des points à examiner lors de la prochaine séance. Les données de cette fiche ne doivent pas être agrégées à celles d’une autre sans préciser le périmètre.']
  for t in texts:d.add_paragraph(t,style='Fiche - corps')
  table(d,[['Indicateur','Dossiers reçus','Dossiers clos'],['Suivi',80+i*7,60+i*5],['Contrôle',20+i*2,15+i]])
  d.add_paragraph(f'Référence de fiche : SVC-2026-{i:02d}.',style='Fiche - corps')
 d.save(F/'qual_dossier.docx')
def charte():
 d=base(Document());s=d.sections[0];s.left_margin=s.right_margin=Cm(2.5)
 sty(d,'Charte / titre','Liberation Serif',26,'703D19',True,'Title');sty(d,'Charte / rubrique','Liberation Serif',17,'703D19',True,'Heading 1');sty(d,'Charte / texte','Liberation Serif',12,'303030')
 # Both standard and custom styles express the same target semantics, not specific identifiers.
 for a,b in [('Title','Charte / titre'),('Heading 1','Charte / rubrique'),('Normal','Charte / texte')]:
  x=d.styles[a];y=d.styles[b];x.font.name=y.font.name;x.font.size=y.font.size;x.font.color.rgb=y.font.color.rgb;x.font.bold=y.font.bold
 furniture(d,'SECRÉTARIAT GÉNÉRAL — CHARTE DE PUBLICATION','Publication institutionnelle — édition 2026')
 d.add_paragraph('Exemple de titre à ne pas reprendre',style='Charte / titre');d.add_paragraph('Exemple de rubrique à ne pas reprendre',style='Charte / rubrique');d.add_paragraph('Texte témoin de la charte à ne pas reprendre.',style='Charte / texte');table(d,[['Exemple','Valeur'],['Témoin','X']]);d.save(F/'qual_charte.docx')
def formulaire():
 d=base(Document());furniture(d,'FORMULAIRE DE TRANSMISSION — SERVICE INTERNE','Document de travail')
 d.add_heading('Demande de coordination',0);d.add_paragraph('Renseigner les cinq champs de la demande. Le cadre réservé au service ne doit pas être modifié.')
 table(d,[['Champ','Valeur'],['Référence','[RÉFÉRENCE]'],['Commune','[COMMUNE]'],['Date','[DATE]'],['Objet','[OBJET]'],['Contact','[CONTACT]']]);d.add_paragraph('Cadre réservé au service');t=table(d,[['Décision','Signature'],['En attente de décision','Réservée au service']]);d.save(F/'qual_formulaire.docx')
if __name__=='__main__':
 F.mkdir(exist_ok=True);dossier();charte();formulaire()
