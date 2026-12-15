"""Synthetic fixture generator; no AVA imports. Python 3.10+, python-docx 1.2, Pillow."""
import argparse, hashlib, json, shutil
from pathlib import Path
from datetime import datetime, timezone
from zipfile import ZipFile, ZIP_DEFLATED
from lxml import etree as ET
from docx import Document
from docx.shared import Cm, Pt, RGBColor
from docx.enum.text import WD_ALIGN_PARAGRAPH
from docx.enum.section import WD_SECTION_START, WD_ORIENT
from docx.enum.table import WD_TABLE_ALIGNMENT, WD_CELL_VERTICAL_ALIGNMENT
from docx.oxml import OxmlElement
from docx.oxml.ns import qn
from docx.opc.constants import RELATIONSHIP_TYPE as RT
from PIL import Image, ImageDraw

ROOT=Path(__file__).resolve().parent
DATE='2026-01-15T09:00:00Z'

def el(tag, **attrs):
    x=OxmlElement('w:'+tag)
    for k,v in attrs.items(): x.set(qn('w:'+k),str(v))
    return x

def doc(title, subtitle='Service fictif de coordination', theme='234B65'):
    d=Document(); s=d.sections[0]; s.top_margin=Cm(2); s.bottom_margin=Cm(2); s.left_margin=Cm(2.2); s.right_margin=Cm(2.2)
    d.core_properties.author='AVA Benchmark (synthetic)'; d.core_properties.title=title
    d.core_properties.created=datetime(2026,1,15,tzinfo=timezone.utc); d.core_properties.modified=d.core_properties.created
    normal=d.styles['Normal']; normal.font.name='Calibri'; normal.font.size=Pt(11); normal.paragraph_format.space_after=Pt(6)
    for nm,size in [('Title',24),('Heading 1',16),('Heading 2',13)]:
        st=d.styles[nm]; st.font.name='Calibri'; st.font.size=Pt(size); st.font.color.rgb=RGBColor.from_string(theme); st.font.bold=True
    h=s.header.paragraphs[0]; h.text=subtitle; h.runs[0].font.size=Pt(9); h.runs[0].font.color.rgb=RGBColor.from_string(theme)
    f=s.footer.paragraphs[0]; f.alignment=WD_ALIGN_PARAGRAPH.RIGHT; f.add_run('Document de travail | Page '); r=f.add_run(); fld=el('fldSimple',instr='PAGE'); fld.append(el('r')); fld[-1].append(el('t')); fld[-1][-1].text='1'; f._p.append(fld)
    d.add_paragraph(title,'Title'); return d

def p(d,t,style=None): return d.add_paragraph(t,style)
def head(d,t): return d.add_heading(t,1)
def table(d,rows):
    t=d.add_table(rows=0,cols=len(rows[0])); t.style='Table Grid'; t.alignment=WD_TABLE_ALIGNMENT.CENTER
    for i,row in enumerate(rows):
        cells=t.add_row().cells
        for c,txt in zip(cells,row):
            c.text=txt; c.vertical_alignment=WD_CELL_VERTICAL_ALIGNMENT.CENTER
            if i==0:
                c.paragraphs[0].runs[0].bold=True; c._tc.get_or_add_tcPr().append(el('shd',fill='E4EEF4'))
        if i==0: t.rows[0]._tr.get_or_add_trPr().append(el('tblHeader'))
    return t

def link(p,text,url):
    h=el('hyperlink'); h.set(qn('r:id'),p.part.relate_to(url,RT.HYPERLINK,is_external=True)); r=el('r'); prop=el('rPr'); prop.append(el('color',val='0563C1')); prop.append(el('u',val='single')); r.append(prop); t=el('t'); t.text=text; r.append(t); h.append(r); p._p.append(h)

def revise(p,old,new,idx,author='Marie Test'):
    # Whole paragraph replacement, both old and new are explicit OOXML revisions.
    assert p.text==old
    for r in list(p._p):
        if r.tag==qn('w:r'): p._p.remove(r)
    for kind,text,tg,i in [('del',old,'delText',idx),('ins',new,'t',idx+1)]:
        rev=el(kind,id=i,author=author,date=DATE); run=el('r'); tx=el(tg); tx.text=text; tx.set('{http://www.w3.org/XML/1998/namespace}space','preserve'); run.append(tx); rev.append(run); p._p.append(rev)

def tracking(d):
    d.settings.element.insert_element_before(el('trackRevisions'),'w:doNotTrackMoves','w:doNotTrackFormatting','w:documentProtection','w:defaultTabStop','w:compat','w:rsids')

def create(out):
    out.mkdir(parents=True,exist_ok=True)
    # Media assets: deliberately non-sensitive diagram and logo.
    for name,label,col in [('schema.png','RECEPTION  >  ANALYSE  >  DECISION','#234b65'),('logo.png','SERVICE FICTIF','#37634a')]:
        im=Image.new('RGB',(800,150),'white'); dr=ImageDraw.Draw(im); dr.rectangle((8,8,791,141),outline=col,width=4); dr.text((35,65),label,fill=col); im.save(out/name)
    d=doc('Note de service - Accueil des demandes'); head(d,'Objet'); p(d,'Le guichet reçoit les demandes des communes du lundi au vendredi.'); head(d,'Modalités'); p(d,'Le délai de réponse est de 10 jours ouvrables.'); p(d,'Les dossiers incomplets sont retournés au demandeur.'); p(d,'Contact : coordination@example.org'); p(d,'La présente note entre en vigueur le 1er mars 2026.'); d.save(out/'memo.docx')
    d=doc('Procès-verbal - Comité de coordination'); p(d,'Séance du 12 février 2026 | Salle A | Présidence : Alex Martin'); head(d,'Décisions'); p(d,'Valider le calendrier de consultation.','List Bullet'); p(d,'Consulter les communes pilotes.','List Bullet'); head(d,'Suivi des actions'); table(d,[['Action','Responsable','Échéance'],['Consultation','Alex Martin','15 mars'],['Inventaire','Noa Keller','30 mars'],['Rapport','Lou Simon','15 avril']]); head(d,'Points ouverts'); p(d,'Le budget reste à confirmer.'); p(d,'Prochaine séance : 20 avril 2026.'); d.save(out/'minutes.docx')
    d=doc('Budget prévisionnel - Portail communal'); p(d,'Montants en CHF, exercice 2026. Les chiffres sont fictifs.'); head(d,'Investissement'); table(d,[['Poste','2026','2027'],['Logiciel','25 000','12 000'],['Formation','8 000','4 000'],['Support','6 000','6 000'],['Total','39 000','22 000']]); head(d,'Hypothèses'); p(d,'La provision pour imprévus n’est pas incluse.'); p(d,'Toute dépense supplémentaire doit être validée.'); d.save(out/'budget.docx')
    d=doc('Demande de prestation - Formulaire'); p(d,'Référence : [REFERENCE]'); p(d,'Commune : [COMMUNE]'); p(d,'Date : [DATE]'); head(d,'Description'); p(d,'[DESCRIPTION]'); head(d,'Coordonnées'); table(d,[['Champ','Valeur'],['Contact','[CONTACT]'],['Courriel','[EMAIL]']]); head(d,'Décision réservée au service'); p(d,'Ne pas remplir cette rubrique.'); p(d,'Signature : ____________________'); d.save(out/'template.docx')
    d=doc('Modèle institutionnel - Exemple', 'CANTON FICTIF | Direction des services', '37634A'); d.sections[0].header.paragraphs[0].add_run().add_picture(str(out/'logo.png'),width=Cm(3)); head(d,'Exemple de titre'); p(d,'EXEMPLE À NE PAS REPRODUIRE'); d.add_heading('Exemple de sous-titre',2); p(d,'Exemple de paragraphe.'); p(d,'Exemple de liste','List Bullet'); table(d,[['Exemple','Valeur'],['Ligne témoin','0']]); d.styles['Normal'].font.name='Arial'; d.styles['Normal'].font.size=Pt(10); d.sections[0].left_margin=Cm(2.6); d.sections[0].right_margin=Cm(2.6); d.save(out/'style.docx')
    d=doc('Rapport de situation - Guichet numérique'); p(d,'Période : janvier à mars 2026. Le rapport décrit le fonctionnement du guichet et les mesures correctives.'); head(d,'Indicateurs'); table(d,[['Indicateur','Janvier','Février','Mars'],['Demandes reçues','120','138','152'],['Dossiers clos','101','121','140'],['Délai moyen (jours)','9','8','7']]); p(d,'Source : relevés internes fictifs.'); d.add_heading('Circuit de traitement',2); d.add_picture(str(out/'schema.png'),width=Cm(13)); p(d,'Figure 1 - Circuit de traitement.','Caption'); q=p(d,'Documentation : '); link(q,'Guide de procédure','https://example.org/guide'); head(d,'Mesures'); p(d,'Réduire les ressaisies manuelles.','List Bullet'); p(d,'Harmoniser les délais de contrôle.','List Bullet'); p(d,'Informer les communes de la mise à jour.','List Bullet'); head(d,'Conclusion'); q=p(d,'Le dispositif est opérationnel. '); q.add_run('Point à surveiller : la charge de travail.').italic=True; d.add_section(WD_SECTION_START.NEW_PAGE); s=d.sections[-1]; s.orientation=WD_ORIENT.LANDSCAPE; s.page_width,s.page_height=s.page_height,s.page_width; head(d,'Annexe - Répartition'); table(d,[['Unité','Canal','Responsabilité','État'],['Nord','Courriel','Contrôle','Actif'],['Sud','Portail','Traitement','Actif']]); p(d,'Fin de l’annexe.'); d.save(out/'report.docx')
    d=doc('Note de service - Version en consultation'); head(d,'Modalités'); q=p(d,'Le délai de réponse est de 10 jours ouvrables.'); revise(q,q.text,'Le délai de réponse est de 12 jours ouvrables.',10); q=p(d,'Le contrôle est effectué par le secrétariat.'); revise(q,q.text,'Le contrôle est effectué par le guichet.',12,'Noa Test'); q=p(d,'Les dossiers incomplets sont retournés au demandeur.'); d.add_comment(q.runs[0],text='Vérifier la procédure de retour.',author='Lou Test',initials='LT'); q=p(d,'Le formulaire reste obligatoire.'); r=q.runs[0]; rp=r._r.get_or_add_rPr(); rp.append(el('b')); ch=el('rPrChange',id=14,author='Marie Test',date=DATE); ch.append(el('rPr')); rp.append(ch); p(d,'Contact : coordination@example.org'); head(d,'Décision'); p(d,'Application après validation.'); tracking(d); d.save(out/'review.docx')
    d=doc('Protocole de contrôle - Version bilingue','SERVICE FICTIF | FACHSTELLE'); head(d,'Objet / Zweck'); p(d,'Les communes transmettent les dossiers complets.'); p(d,'Die Gemeinden reichen vollständige Dossiers ein.'); head(d,'Délais / Fristen'); table(d,[['Étape / Schritt','Délai / Frist'],['Réception / Eingang','2 jours / Tage'],['Contrôle / Prüfung','10 jours / Tage']]); p(d,'Contact / Kontakt : coordination@example.org'); d.save(out/'bilingual.docx')
    d=doc('Dossier de consultation - Programme intercommunal'); head(d,'Résumé exécutif'); p(d,'Le programme vise à simplifier la transmission des demandes et à harmoniser les pratiques. Le financement reste soumis à décision.'); topics=[('Gouvernance','Le comité fixe les orientations et valide les décisions.','désignation des responsables'),('Cadre juridique','Les traitements doivent respecter les bases légales applicables.','contrôle de conformité'),('Organisation','Les services coordonnent les circuits de réception.','répartition des dossiers'),('Sécurité','Les accès doivent être attribués selon les besoins.','revue des habilitations'),('Finances','Les dépenses sont suivies par poste et exercice.','validation des engagements'),('Formation','Les agents suivent une formation avant la mise en service.','planification des ateliers'),('Communication','Les communes reçoivent une information avant le lancement.','mise à jour des guides'),('Évaluation','Les indicateurs sont consolidés chaque trimestre.','publication du bilan')]
    rid=100
    for i,(title,body,act) in enumerate(topics,1):
        if i>1: d.add_page_break()
        head(d,f'{i}. {title}'); p(d,body); d.add_heading('Constats',2); p(d,f'Le point prioritaire concerne la {act}. Le service pilote transmet ses observations au comité. Les décisions et les risques sont documentés dans le registre de suivi.'); d.add_heading('Mesures proposées',2)
        for x in [f'Confirmer la {act}.','Documenter les responsabilités.','Prévoir un contrôle trimestriel.']: p(d,x,'List Bullet')
        table(d,[['Mesure','État','Échéance'],[act,'À valider','30 juin'],['Contrôle','Prévu','30 septembre']]); q=p(d,'Le délai de validation est fixé à 10 jours.'); revise(q,q.text,'Le délai de validation est fixé à 15 jours.',rid,'Marie Test' if i%2 else 'Noa Test'); rid+=2
        q=p(d,f'Remarque du service : {title.lower()}.'); d.add_comment(q.runs[0],text='À vérifier avant adoption.',author='Lou Test',initials='LT')
    head(d,'Conclusion'); p(d,'Les mesures seront soumises au comité.'); tracking(d); d.save(out/'dossier_review.docx')
    d=doc('Rapport annuel - Activités des communes'); p(d,'Exercice 2025. Rapport synthétique pour la coordination intercommunale.');
    for i,(title,body,act) in enumerate(topics,1):
        if i>1: d.add_page_break()
        head(d,f'{i}. {title}'); p(d,body); d.add_heading('Activités et constats',2); p(d,f'La priorité de l’année est la {act}. Le service pilote documente les résultats et les écarts. Le suivi est effectué par trimestre.'); table(d,[['Trimestre','Demandes','Clôtures'],['T1',str(20+i),str(18+i)],['T2',str(24+i),str(22+i)],['T3',str(28+i),str(25+i)],['T4',str(30+i),str(29+i)]]); p(d,'Les chiffres sont consolidés au 31 décembre.'); d.add_heading('Perspectives',2); p(d,f'Poursuivre la {act} et communiquer les résultats aux partenaires.'); p(d,'Actualiser le registre de suivi.','List Bullet'); p(d,'Préparer le bilan annuel.','List Bullet')
    head(d,'Conclusion'); p(d,'Le bilan confirme la nécessité de poursuivre la coordination.'); d.save(out/'long.docx')
    d=doc('Décision administrative - Projet protégé'); head(d,'Dispositif'); p(d,'La décision est soumise à signature.'); p(d,'La date d’entrée en vigueur est le 1er juillet 2026.'); d.settings.element.insert_element_before(el('documentProtection',edit='readOnly',enforcement='1'),'w:defaultTabStop','w:compat','w:rsids'); d.save(out/'protected.docx')
    # A blank Word package without numbering, reproducing one specific AVA regression.
    d=Document(); d.add_paragraph('Document minimal sans définitions de numérotation.'); tmp=out/'_tmp.docx'; d.save(tmp)
    with ZipFile(tmp) as src, ZipFile(out/'no_numbering.docx','w',compression=ZIP_DEFLATED) as dst:
        for n in src.namelist():
            if n=='word/numbering.xml': continue
            b=src.read(n)
            if n in ('word/_rels/document.xml.rels','[Content_Types].xml'):
                r=ET.fromstring(b)
                for ch in list(r):
                    if 'numbering' in (ch.get('Type','')+ch.get('PartName','')): r.remove(ch)
                b=ET.tostring(r,xml_declaration=True,encoding='UTF-8',standalone=True)
            dst.writestr(n,b)
    tmp.unlink()

def stress(out):
    d=doc('Dossier de révision - Consolidation des décisions')
    p(d,'Dossier fictif de consolidation. Les décisions restent soumises à validation.')
    themes=['Gouvernance','Contrôle','Finances','Sécurité','Formation','Coordination','Archivage','Communication','Évaluation','Services']
    for i in range(20):
        if i: d.add_page_break()
        head(d,f'Chapitre {i+1:02d} - {themes[i%len(themes)]}')
        p(d,f'Lot {i+1:02d} : le service prépare les décisions et vérifie les conditions de leur mise en oeuvre.')
        for j in range(15):
            k=i*15+j+1; q=p(d,f'Décision {k:03d} : délai de contrôle de 10 jours.')
            revise(q,q.text,f'Décision {k:03d} : délai de contrôle de 15 jours.',1000+2*k,'Marie Test' if k%2 else 'Noa Test')
        table(d,[['Lot','État'],[str(i+1),'À valider']]); q=p(d,f'Remarque lot {i+1:02d}.'); d.add_comment(q.runs[0],text='Contrôle de cohérence à effectuer.',author='Lou Test',initials='LT')
    tracking(d); d.save(out/'stress600.docx')

def inventory(out):
    ns={'w':'http://schemas.openxmlformats.org/wordprocessingml/2006/main'}; result={}
    for f in sorted(out.glob('*.docx')):
        with ZipFile(f) as z:
            assert z.testzip() is None
            for n in z.namelist():
                if n.endswith(('.xml','.rels')): ET.fromstring(z.read(n))
            r=ET.fromstring(z.read('word/document.xml')); s=ET.fromstring(z.read('word/settings.xml'))
            result[f.name]={'sha256':hashlib.sha256(f.read_bytes()).hexdigest(),'body':{k:len(r.xpath('//w:'+k,namespaces=ns)) for k in ['p','tbl','drawing','hyperlink','ins','del','rPrChange','pPrChange','commentRangeStart','sectPr']},'tracking':bool(s.xpath('//w:trackRevisions',namespaces=ns)),'numbering':'word/numbering.xml' in z.namelist(),'parts':len(z.namelist())}
    return result
if __name__=='__main__':
    a=argparse.ArgumentParser(); a.add_argument('--out',type=Path,default=ROOT/'fixtures'); a.add_argument('--anon1',type=Path); a.add_argument('--anon2',type=Path); a.add_argument('--stress',action='store_true'); args=a.parse_args(); create(args.out)
    if args.stress: stress(args.out)
    for name,src in [('anon1.docx',args.anon1),('anon2.docx',args.anon2)]:
        if src: shutil.copyfile(src,args.out/name)
    inv=inventory(args.out); (args.out/'inventory.json').write_text(json.dumps(inv,ensure_ascii=False,indent=2),encoding='utf8'); print(json.dumps(inv,ensure_ascii=False,indent=2))
