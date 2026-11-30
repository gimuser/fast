from pptx import Presentation
from pptx.util import Inches, Pt
from pptx.dml.color import RGBColor
from pptx.enum.shapes import MSO_SHAPE, MSO_CONNECTOR
from pptx.enum.text import PP_ALIGN, MSO_ANCHOR

P=Presentation(); P.slide_width=Inches(13.333); P.slide_height=Inches(7.5)
N=RGBColor(23,54,93); B=RGBColor(39,132,199); T=RGBColor(24,150,145); O=RGBColor(224,151,55)
I=RGBColor(37,43,51); M=RGBColor(102,113,126); PA=RGBColor(234,240,247); PT=RGBColor(230,245,243)
PO=RGBColor(250,243,231); L=RGBColor(220,228,237); W=RGBColor(255,255,255); R=RGBColor(190,77,77)
F='Aptos'
def tx(s,x,y,w,h,t,z=15,c=I,b=False,a=PP_ALIGN.LEFT,v=MSO_ANCHOR.MIDDLE):
 q=s.shapes.add_textbox(Inches(x),Inches(y),Inches(w),Inches(h)); f=q.text_frame; f.clear(); f.word_wrap=True
 f.margin_left=f.margin_right=Inches(.025); f.margin_top=f.margin_bottom=Inches(.02); f.vertical_anchor=v
 for k,line in enumerate(t.split('\n')):
  p=f.paragraphs[0] if k==0 else f.add_paragraph(); p.alignment=a; p.space_after=Pt(2)
  r=p.add_run(); r.text=line; r.font.name=F; r.font.size=Pt(z); r.font.bold=b; r.font.color.rgb=c
 return q
def box(s,x,y,w,h,fill=W,edge=L):
 q=s.shapes.add_shape(MSO_SHAPE.ROUNDED_RECTANGLE,Inches(x),Inches(y),Inches(w),Inches(h)); q.fill.solid(); q.fill.fore_color.rgb=fill; q.line.color.rgb=edge; q.line.width=Pt(.9); return q
def ln(s,x1,y1,x2,y2,c=B,z=1.5):
 q=s.shapes.add_connector(MSO_CONNECTOR.STRAIGHT,Inches(x1),Inches(y1),Inches(x2),Inches(y2)); q.line.color.rgb=c; q.line.width=Pt(z); return q
def pill(s,x,y,w,t,fill=PA,c=N):
 box(s,x,y,w,.34,fill,fill); tx(s,x+.04,y+.015,w-.08,.29,t,10,c,True,PP_ALIGN.CENTER)
def card(s,x,y,w,h,t,d,c=B,fill=W,ts=17,ds=14):
 box(s,x,y,w,h,fill,L); q=s.shapes.add_shape(MSO_SHAPE.RECTANGLE,Inches(x),Inches(y+.12),Inches(.055),Inches(h-.24)); q.fill.solid(); q.fill.fore_color.rgb=c; q.line.fill.background()
 tx(s,x+.22,y+.14,w-.4,.4,t,ts,N,True); tx(s,x+.22,y+.58,w-.4,h-.68,d,ds,I,False,v=MSO_ANCHOR.TOP)
def lb(s,x,y,w,h,t,d='',fill=PA,edge=B):
 box(s,x,y,w,h,fill,edge); tx(s,x+.08,y+.07,w-.16,.38,t,13,N,True,PP_ALIGN.CENTER)
 if d: tx(s,x+.08,y+.46,w-.16,h-.5,d,10,M,False,PP_ALIGN.CENTER,MSO_ANCHOR.TOP)
def slide(ch,title,sub,n):
 s=P.slides.add_slide(P.slide_layouts[6]); s.background.fill.solid(); s.background.fill.fore_color.rgb=W
 tx(s,.68,.25,10,.26,ch.upper(),10,B,True); tx(s,.68,.62,12,.58,title,27,N,True)
 tx(s,.70,1.24,12,.38,sub,13,M)
 ln(s,.68,7.08,12.65,7.08,L,.8); tx(s,.70,7.11,9,.2,'USMS  •  MASTER DATA SCIENCE  •  MÉTHODE FAST',8,M)
 tx(s,11.95,7.10,.68,.22,f'{n:02d} / 14',8,M,False,PP_ALIGN.RIGHT); return s

# 01 Cover
s=P.slides.add_slide(P.slide_layouts[6]); s.background.fill.solid(); s.background.fill.fore_color.rgb=W
tx(s,.78,.48,8,.3,'UNIVERSITÉ SULTAN MOULAY SLIMANE',12,N,True); tx(s,.78,.82,8.5,.25,'FACULTÉ DES SCIENCES APPLIQUÉES  •  BÉNI MELLAL',9,M,True); ln(s,.78,1.28,12.55,1.28,L)
pill(s,.82,1.82,1.55,'ANALYSE FONCTIONNELLE',PA,B)
tx(s,.78,2.42,8.7,1.22,'LA MÉTHODE\nFAST',38,N,True); tx(s,.82,4.02,8.7,.45,'Function Analysis System Technique',21,B,True)
tx(s,.82,4.56,8.6,.6,'Comprendre le besoin, structurer les fonctions,\nvalider leur logique.',17,M)
for y,t,fill,c in [(2.15,'POURQUOI ?',PA,N),(3.46,'FONCTION',PT,T),(4.77,'COMMENT ?',PO,O)]:
 box(s,9.55,y,2.65,.82,fill,fill); tx(s,9.68,y+.1,2.39,.6,t,16,c,True,PP_ALIGN.CENTER)
 if y<4.7: ln(s,10.88,y+.83,10.88,y+1.3,B,2)
ln(s,.78,6.15,12.55,6.15,L); tx(s,.82,6.32,7.4,.32,'Présenté par : [Noms des présentateurs]',12,I,True)
tx(s,.82,6.68,8.8,.22,'Master Data Science et Sécurité des Systèmes d’Information',9,M); tx(s,11.15,6.55,1.35,.25,'EXPOSÉ',10,B,True,PP_ALIGN.RIGHT)

# 02 Roadmap
s=slide('Introduction','Parcours de la présentation',"Six étapes pour comprendre la logique FAST et l'appliquer à un cas concret.",2)
items=[('01','Le besoin','Pourquoi analyser avant de choisir une solution ?',B),('02','Les fonctions','Définir ce que le système doit faire.',T),('03','La logique FAST','Relier les fonctions par Pourquoi / Comment / Quand.',O),('04','La construction','Construire et vérifier un diagramme.',B),('05','L’application','Étudier la gestion des dossiers étudiants.',T),('06','La synthèse','Retenir les apports et les limites.',O)]
for i,(n,t,d,c) in enumerate(items):
 x=.82+i%3*4.12; y=2.02+i//3*1.78; box(s,x,y,3.72,1.38); pill(s,x+.18,y+.18,.55,n,PA,c); tx(s,x+.88,y+.15,2.6,.36,t,17,N,True); tx(s,x+.2,y+.68,3.3,.52,d,12,I,False,v=MSO_ANCHOR.TOP)

# 03 Why
s=slide('01 • Le besoin','Pourquoi analyser les fonctions avant la solution ?','Partir du besoin évite de confondre le problème à résoudre avec une technologie particulière.',3)
for x,t,d,c in [(.82,'1. Besoin',"Ce que l'utilisateur cherche réellement à obtenir.",B),(4.82,'2. Fonction','Le service que le système doit rendre, indépendamment de la solution.',T),(8.82,'3. Solution','Le moyen technique retenu pour assurer la fonction.',O)]: card(s,x,2.05,3.68,2.05,t,d,c)
ln(s,4.5,3.07,4.78,3.07); ln(s,8.5,3.07,8.78,3.07)
box(s,1.05,4.62,11.2,1.05,PA,PA); tx(s,1.32,4.78,10.65,.68,'Que doit faire le système avant de décider comment le réaliser ?',19,N,True,PP_ALIGN.CENTER)
tx(s,1.1,5.98,11,.4,"FAST aide l'équipe à rendre explicites les fonctions nécessaires et leurs relations logiques.",14,M,False,PP_ALIGN.CENTER)

# 04 Function
s=slide('02 • Les fonctions','Une fonction : un verbe actif + un nom mesurable','Formuler le service attendu sans décrire prématurément un outil ou une technologie.',4)
box(s,.9,2.02,5.45,1.2,PA,PA); tx(s,1.12,2.2,5,.3,'VERBE ACTIF',11,B,True,PP_ALIGN.CENTER); tx(s,1.12,2.55,5,.43,'Enregistrer',24,N,True,PP_ALIGN.CENTER)
tx(s,6.42,2.35,.45,.42,'+',22,M,True,PP_ALIGN.CENTER)
box(s,6.98,2.02,5.45,1.2,PT,PT); tx(s,7.2,2.2,5,.3,'NOM MESURABLE',11,T,True,PP_ALIGN.CENTER); tx(s,7.2,2.55,5,.43,'Dossier étudiant',24,N,True,PP_ALIGN.CENTER)
card(s,.9,3.72,5.45,1.38,'À éviter','« Utiliser une base de données » : décrit déjà une solution.',R)
card(s,6.98,3.72,5.45,1.38,'À privilégier','« Enregistrer un dossier » : exprime la fonction attendue.',T)
tx(s,1,5.6,11.2,.5,'Une bonne formulation reste courte, précise et centrée sur le besoin.',15,N,True,PP_ALIGN.CENTER)

# 05 How Why When
s=slide('03 • La logique FAST','Trois questions pour tester les relations','HOW et WHY structurent la logique horizontale ; WHEN repère les fonctions simultanées ou causées.',5)
lb(s,.95,2.72,2.75,1.02,'Assurer le suivi','Fonction d’ordre supérieur',PA,B); lb(s,5.2,2.72,2.75,1.02,'Gérer les dossiers','Fonction de base',PT,T); lb(s,9.48,2.72,2.75,1.02,'Enregistrer les données','Fonction secondaire requise',PO,O)
ln(s,3.7,3.23,5.17,3.23); ln(s,7.95,3.23,9.45,3.23); tx(s,3.75,2.25,1.35,.3,'POURQUOI ?',11,B,True,PP_ALIGN.CENTER); tx(s,8.02,2.25,1.35,.3,'COMMENT ?',11,O,True,PP_ALIGN.CENTER)
tx(s,3.72,3.55,1.4,.28,'← vers la gauche',9,M,False,PP_ALIGN.CENTER); tx(s,8.02,3.55,1.4,.28,'vers la droite →',9,M,False,PP_ALIGN.CENTER)
ln(s,6.58,3.76,6.58,4.62,T,1.8); lb(s,5.2,4.66,2.75,.82,'Contrôler les données','Fonction liée par WHEN',PT,T); pill(s,6.1,4.18,.95,'QUAND ?',PT,T)
tx(s,1.02,5.82,11.2,.5,'WHEN ne désigne pas une heure : « lorsque cette fonction est réalisée, quelle autre fonction doit aussi l’être ? »',13,M,False,PP_ALIGN.CENTER)

# 06 Anatomy
s=slide('03 • La logique FAST','Lire l’anatomie d’un diagramme FAST','Le diagramme situe les fonctions dans le périmètre étudié et distingue le chemin logique des fonctions de soutien.',6)
tx(s,.9,2.03,2,.28,'OBJECTIF SUPÉRIEUR',10,M,True); ln(s,2.55,2.15,2.55,4.68,B,1.6); ln(s,10.6,2.15,10.6,4.68,B,1.6); tx(s,2.7,2.03,7.5,.28,'PÉRIMÈTRE DE L’ÉTUDE',10,B,True,PP_ALIGN.CENTER)
lb(s,.9,2.75,1.5,.92,'Pourquoi','Objectif',PA,B); lb(s,3,2.75,2.1,.92,'Fonction de base','Besoin central',PT,T); lb(s,5.72,2.75,2,.92,'Fonction requise','Nécessaire',PO,O); lb(s,8.3,2.75,2,.92,'Fonction secondaire','Détail / réalisation',PA,B)
ln(s,2.42,3.21,2.97,3.21); ln(s,5.1,3.21,5.69,3.21); ln(s,7.72,3.21,8.27,3.21); ln(s,6.72,3.68,6.72,4.35,T,1.6)
lb(s,5.72,4.38,2,.72,'Fonction de soutien','Liée par WHEN',PT,T)
tx(s,.92,5.55,11.3,.65,'Un FAST n’est pas un organigramme ni un diagramme technique. Il représente des relations entre fonctions.',14,N,True,PP_ALIGN.CENTER)

# 07 Steps
s=slide('04 • Construire','Construire un diagramme en cinq étapes','La logique se construit collectivement, puis se vérifie dans les deux directions.',7)
steps=[('01','Délimiter','Définir le système et son périmètre.',B),('02','Formuler','Exprimer le besoin et la fonction de base.',T),('03','Développer HOW','Demander comment la fonction est assurée.',O),('04','Tester WHY / WHEN','Vérifier la raison d’être et les fonctions simultanées.',B),('05','Valider','Repérer les oublis, doublons et incohérences.',T)]
for i,(n,t,d,c) in enumerate(steps):
 y=1.98+i*.88; pill(s,1.05,y+.1,.62,n,PA,c); tx(s,1.95,y,2.7,.45,t,17,N,True); tx(s,4.85,y,7.1,.45,d,14,I)
 if i<4: ln(s,1.36,y+.48,1.36,y+.86,L,1.8)
box(s,1.05,6.45,11.15,.38,PA,PA); tx(s,1.2,6.47,10.85,.3,'Chaque fonction doit avoir une raison d’être et contribuer à une fonction supérieure.',11,N,True,PP_ALIGN.CENTER)

# 08 Case
s=slide('05 • Application','Cas d’étude : gestion des dossiers étudiants','Cas pédagogique : une administration souhaite fiabiliser le suivi des dossiers étudiants.',8)
card(s,.92,2.03,3.65,2.1,'Situation','Informations dispersées, saisies répétitives et difficulté à retrouver l’historique.',B)
card(s,4.84,2.03,3.65,2.1,'Besoin','Disposer d’un suivi fiable et cohérent des dossiers étudiants.',T)
card(s,8.76,2.03,3.65,2.1,'Périmètre','Enregistrement, consultation, mise à jour et contrôle des dossiers.',O)
tx(s,1.02,4.72,11.2,.35,'PARTIES PRENANTES',12,B,True)
for i,(t,c) in enumerate([('Personnel administratif',PA),('Responsables pédagogiques',PT),('Étudiants (selon droits)',PO)]):
 x=1.02+i*3.95; box(s,x,5.18,3.55,.72,c,c); tx(s,x+.1,5.3,3.35,.44,t,13,N,True,PP_ALIGN.CENTER)
tx(s,1.05,6.2,11,.35,'Quelles fonctions sont indispensables pour répondre à ce besoin ?',14,I,True,PP_ALIGN.CENTER)

# 09 FAST diagram
s=slide('05 • Application','Exemple de diagramme FAST : dossier étudiant','Modèle simplifié à discuter et valider avec les parties prenantes du système étudié.',9)
ln(s,2.52,2.15,2.52,5.65,B,1.7); ln(s,10.8,2.15,10.8,5.65,B,1.7); tx(s,2.7,2.03,7.9,.25,'PÉRIMÈTRE DU SYSTÈME ÉTUDIÉ',10,B,True,PP_ALIGN.CENTER)
lb(s,.72,3.05,1.6,1.05,'Assurer le suivi','Objectif supérieur',PA,B); lb(s,2.85,3.05,2.1,1.05,'Gérer les dossiers','Fonction de base',PT,T); lb(s,5.45,3.05,2.05,1.05,'Enregistrer les dossiers','Fonction requise',PO,O); lb(s,8,3.05,2.45,1.05,'Consulter / mettre à jour','Fonctions requises',PA,B)
ln(s,2.34,3.57,2.82,3.57); ln(s,4.97,3.57,5.42,3.57); ln(s,7.52,3.57,7.97,3.57)
tx(s,2.65,2.54,2,.28,'← POURQUOI',10,B,True,PP_ALIGN.CENTER); tx(s,6.02,2.54,2.2,.28,'COMMENT →',10,O,True,PP_ALIGN.CENTER)
ln(s,6.48,4.1,6.48,4.65,T,1.7); ln(s,9.2,4.1,9.2,4.65,T,1.7)
lb(s,5.25,4.7,2.45,.78,'Contrôler les données','Soutien / qualité',PT,T); lb(s,8,4.7,2.45,.78,'Sécuriser les accès','Soutien / sécurité',PT,T); pill(s,5.92,5.63,1.1,'WHEN',PT,T)
tx(s,.92,6.12,11.4,.45,"Le diagramme est une hypothèse de travail : sa validité dépend de la cohérence HOW / WHY et de l’accord de l’équipe.",12,M,False,PP_ALIGN.CENTER)

# 10 Verify
s=slide('05 • Application','Vérifier la logique : le test des trois questions','Un diagramme est utile si les relations entre fonctions peuvent être expliquées et acceptées.',10)
card(s,.92,2.02,3.65,2.08,'Test WHY','Pourquoi gérer les dossiers ?\n→ Pour assurer le suivi administratif.',B)
card(s,4.84,2.02,3.65,2.08,'Test HOW','Comment assurer le suivi ?\n→ En gérant les dossiers et leurs informations.',O)
card(s,8.76,2.02,3.65,2.08,'Test WHEN','Quelles fonctions sont liées en même temps ?\n→ Contrôler les données et sécuriser les accès.',T)
box(s,1.02,4.72,11.25,1.08,PA,PA); tx(s,1.28,4.9,10.72,.7,'Si la réponse ne paraît pas logique, revoir la formulation, l’ordre ou les fonctions manquantes.',16,N,True,PP_ALIGN.CENTER)
tx(s,1.05,6.12,11.1,.35,'Le diagramme se construit par itérations : il dépend du contexte et de l’accord de l’équipe.',12,M,False,PP_ALIGN.CENTER)

# 11 Function vs solution
s=slide('05 • Application','Ne pas confondre fonction et solution technique','L’analyse fonctionnelle clarifie d’abord le service attendu ; plusieurs solutions peuvent ensuite être comparées.',11)
box(s,.92,2,5.42,3.65,PT,PT); tx(s,1.2,2.2,4.85,.42,'FONCTION ATTENDUE',17,T,True,PP_ALIGN.CENTER); tx(s,1.25,2.88,4.75,.62,'Enregistrer un dossier étudiant',21,N,True,PP_ALIGN.CENTER); tx(s,1.35,3.76,4.55,.85,'Décrit ce que le système doit assurer,\nsans imposer le moyen.',15,I,False,PP_ALIGN.CENTER)
box(s,6.72,2,5.42,3.65,PO,PO); tx(s,7,2.2,4.85,.42,'SOLUTIONS POSSIBLES',17,O,True,PP_ALIGN.CENTER)
for i,t in enumerate(['Formulaire web','Application mobile','Saisie assistée au guichet']):
 y=2.92+i*.72; box(s,7.45,y,3.95,.52,W,L); tx(s,7.58,y+.05,3.68,.4,t,14,N,True,PP_ALIGN.CENTER)
tx(s,1.05,6.08,11.2,.45,'La comparaison des solutions vient après la clarification des fonctions et des critères de performance.',14,N,True,PP_ALIGN.CENTER)

# 12 Benefits / limits
s=slide('06 • Synthèse','Apports et limites de la méthode FAST','FAST structure l’analyse fonctionnelle, mais ne remplace pas les autres outils de gestion de projet.',12)
box(s,.92,2.02,5.45,3.78,PT,PT); tx(s,1.22,2.24,4.85,.4,'APPORTS',18,T,True)
for i,t in enumerate(['Clarifie le besoin et le périmètre','Rend visibles les relations entre fonctions','Aide à repérer oublis et redondances','Facilite le dialogue entre acteurs']): tx(s,1.28,2.92+i*.62,4.75,.4,'•  '+t,14,I)
box(s,6.95,2.02,5.45,3.78,PO,PO); tx(s,7.25,2.24,4.85,.4,'LIMITES',18,O,True)
for i,t in enumerate(['Dépend de la qualité des informations','Peut devenir complexe sur un grand système','Demande une validation collective','Ne remplace ni planning, ni budget, ni gestion des risques']): tx(s,7.31,2.92+i*.62,4.75,.48,'•  '+t,14,I)

# 13 Conclusion
s=slide('06 • Synthèse','À retenir','Trois idées essentielles pour utiliser FAST avec pertinence.',13)
for i,(n,t,d,c) in enumerate([('01','Partir du besoin','Décrire ce que le système doit faire avant de choisir une solution.',B),('02','Structurer la logique','Relier les fonctions avec HOW, WHY et WHEN.',T),('03','Vérifier collectivement','Tester les relations, le périmètre et les fonctions manquantes.',O)]):
 y=2.05+i*1.2; pill(s,1.05,y+.15,.68,n,PA,c); tx(s,2.05,y,3.25,.45,t,18,N,True); tx(s,5.25,y,6.55,.52,d,15,I)
box(s,1.05,6,11.1,.55,N,N); tx(s,1.25,6.07,10.7,.38,'FAST transforme un besoin en une logique fonctionnelle explicite.',16,W,True,PP_ALIGN.CENTER)

# 14 References
s=slide('Pour aller plus loin','Références et questions','Sources méthodologiques utilisées pour les définitions et la représentation FAST.',14)
refs=[('WSDOT','Function Analysis System Technique (FAST) Diagram','Guide pédagogique : HOW, WHY, WHEN et exemple de diagramme.','wsdot.wa.gov/publications/fulltext/ProjectMgmt/Website/FAST-Diagram.pdf'),('SAVE International','Function Analysis Guide','Guide sur l’analyse fonctionnelle, la préparation et la validation des diagrammes FAST.','value-eng.org/page/functionanalysisguide'),('U.S. Department of Defense','Value Engineering: A Guidebook of Best Practices and Tools','Guide de pratique présentant le FAST classique et ses principaux éléments.','ac.cto.mil/wp-content/uploads/2020/07/value-engineering-guidebook-of-best-practices-and-tools-SD-24.pdf')]
for i,(org,title,desc,url) in enumerate(refs):
 y=1.95+i*1.25; box(s,.95,y,11.45,1.02); tx(s,1.18,y+.12,2.15,.3,org,12,B,True); tx(s,3.38,y+.1,8.65,.32,title,14,N,True); tx(s,3.38,y+.46,8.65,.25,desc,10,M); tx(s,1.18,y+.72,10.75,.2,url,8,B)
box(s,4.42,6.02,4.45,.62,N,N); tx(s,4.58,6.1,4.13,.42,'MERCI  •  QUESTIONS ?',17,W,True,PP_ALIGN.CENTER)

P.core_properties.title='La méthode FAST — Analyse fonctionnelle'; P.core_properties.subject='Présentation pédagogique en français sur la méthode FAST'; P.core_properties.author='Présentation académique'
P.save('v3.pptx')
check=Presentation('v3.pptx'); assert len(check.slides)==14

# Reproducible FAST v3 builder; 14-slide 16:9 academic deck.
