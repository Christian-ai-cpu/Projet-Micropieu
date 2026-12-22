Attribute VB_Name = "TableauxNFP94262"
Option Explicit
' Couleurs de la charte graphique GEOSKILLS (Bleu Nuit, Bleu Foncé, Bleu Océan, Vert Émeraude ; module Charte)
Private Const COUL_TITRE As Long = 5898259         ' RGB(19, 0, 90) : Bleu Nuit (charte GEOSKILLS)
Private Const COUL_ENTETE As Long = 11371036       ' RGB(28, 130, 173) : Bleu Océan (en-têtes, texte blanc)

' Module « Tableaux NF P94-262 » : crée (ou recrée) la feuille « Tableaux NF P94-262 »
' avec les tableaux de la norme NF P94-262 (juillet 2012) utiles au calcul des
' micropieux. Version MICROPIEUX : seules les lignes des catégories 17 à 20 (M1, M2,
' PIGU / MIGU, PIRS / MIRS) sont reprises ; les tableaux kp max (F.4.2.1) et kc max
' (G.4.2.1) ne sont pas repris (résistance de pointe non prise en compte) :
'   A.1               : classes et catégories de pieux, norme de référence
'   A.9.1             : quantité de coulis recommandée pour le scellement des micropieux
'   C.2.3.1 / C.2.3.2 : facteurs partiels de résistance ELU (durable / accidentel)
'   14.2.1.1 / 14.2.1.2 : facteurs partiels de résistance ELS
'   C.2.4.1 / C.2.4.2 : facteurs de corrélation xi'
'   F.2.1 / G.2.1     : coefficients de modèle (pressiomètre / pénétromètre), ligne
'                       des catégories 10, 15 et 17 à 20
'   F.5.2.1, F.5.2.2, F.5.2.3 : méthode pressiométrique (alpha pieu-sol, paramètres
'                       de fsol, qs max)
'   4.1 / 4.2 (NF EN 1993-5) : perte d'épaisseur due à la corrosion (sols / eau)
'   G.5.2.1, G.5.2.2, G.5.2.3 : méthode pénétrométrique (alpha pieu-sol, paramètres
'                       de fsol, qs max)
'   I.1.3.1 / I.1.3.2 : coefficient rhéologique alpha (sols / rochers), plages
'                       nommées NF_Rheo_* et NF_RheoRoc_* ; module de réaction Kf
'                       (B0 = 0,60 m, courte durée Kf, longue durée Kf / 2)
'   Paramètres de sols : ordre de grandeur de phi', c' et gamma par type de sol
'                       (vérification de la butée), plages NF_ParamSol_*
' Disposition : 3 groupes (généralités ; facteurs partiels, de corrélation et de
' modèle ; méthodes de calcul) et, dans chaque groupe, 3 tableaux côte à côte.
' « - » : pas de valeur dans la norme. Les notes des tableaux sont résumées sous
' chaque tableau ; se reporter à la norme pour leur texte complet.
' Plages nommées créées pour la feuille « Données du projet » : NF_A1_Classe,
' NF_A1_Categorie, NF_A1_Technique, NF_A1_Abreviation, NF_A1_Norme (tableau A.1) et
' NF_Sols (catégories de sol, en-têtes des tableaux qs max).

Private Const NOM_FEUILLE As String = "Tableaux NF P94-262"
' Colonnes de sols : 5 colonnes (pressiomètre, tableaux F.5.2.1, F.5.2.2)
' et 6 colonnes (qs max et méthode pénétrométrique)
Private Const SOLS5 As String = "Argile % CaCO3 < 30 % / Limon / Sols intermédiaires|" & _
    "Sols intermédiaires / Sable / Grave|Craie|Marne et calcaire-marneux|" & _
    "Roche altérée ou fragmentée"
Private Const SOLS6 As String = "Argile % CaCO3 < 30 % / Limon|Sols intermédiaires|" & _
    "Sable / Grave|Craie|Marne et calcaire-marneux|Roche altérée ou fragmentée"

' Disposition des tableaux : par groupes (titre de groupe), 3 tableaux côte à côte
' par ligne. Chaque emplacement fait LARGEUR_EMPL colonnes (tableau de 8 colonnes
' au plus + 1 colonne vide), à partir de la colonne B.
Private Const LARGEUR_EMPL As Long = 9
Private Const NB_PAR_LIGNE As Long = 3
Private mHaut As Long          ' première ligne de la rangée de tableaux en cours
Private mBas As Long           ' ligne libre sous le plus long tableau de la rangée
Private mEmpl As Long          ' emplacement suivant dans la rangée (0 à 2)
Private mEntete As Range       ' ligne d'en-tête du dernier tableau écrit
Private mDonnees As Range      ' lignes de données du dernier tableau écrit

' Charte GEOSKILLS : saisies en vert émeraude clair, valeurs calculées en
' bleu très clair, en-têtes en bleu océan clair, titres en bleu nuit
Public Sub CreerTableauxNFP94262()
    Dim ws As Worksheet, s As String, g As String, c As Long

    Application.ScreenUpdating = False
    On Error Resume Next
    Set ws = ActiveWorkbook.Worksheets(NOM_FEUILLE)
    On Error GoTo Erreur
    If ws Is Nothing Then
        Set ws = ActiveWorkbook.Worksheets.Add(After:=ActiveWorkbook.Worksheets(ActiveWorkbook.Worksheets.Count))
        ws.Name = NOM_FEUILLE
    End If
    ws.Cells.Clear
    g = ChrW(947)                            ' gamma

    With ws.Range(ws.Cells(1, 2), ws.Cells(1, 1 + LARGEUR_EMPL * NB_PAR_LIGNE - 1))
        .Merge
        .Value = "TABLEAUX DE LA NORME NF P94-262 (juillet 2012) - MICROPIEUX"
        .Font.Bold = True
        .Font.Color = COUL_TITRE
        .Font.Size = 14
        .HorizontalAlignment = xlCenter
    End With
    mHaut = 2                                ' deux lignes vides sous le titre de la feuille
    mBas = 2
    mEmpl = 0

    NouveauGroupe ws, "1. GÉNÉRALITÉS", 1
    ' --- Tableau A.1 ---
    ' Version micropieux : catégories 17 à 20 seulement
    s = "1 bis|17|Micropieu type I|M1|NF EN 1536 / 14199 / 12699;" & _
        "1 bis|18|Micropieu type II|M2|NF EN 1536 / 14199 / 12699;" & _
        "8|19|Pieu ou micropieu injecté mode IGU (type III)|PIGU, MIGU|NF EN 1536 / 14199 / 12699;" & _
        "8|20|Pieu ou micropieu injecté mode IRS (type IV)|PIRS, MIRS|NF EN 1536 / 14199 / 12699"
    Placer ws, "Tableau A.1 - Classes et catégories de pieux (micropieux)", _
        "Classe|Catégorie|Technique de mise en oeuvre|Abréviation|Norme de référence", s, _
        "La classe 1 bis complète la classe 1. Les micropieux ne correspondant pas exactement " & _
        "aux types I à IV sont considérés par défaut comme de classe 1 bis (A.9.1)."
    ' Colonnes nommées, utilisées par la feuille « Données du projet »
    NommerColonnes "NF_A1", Array("Classe", "Categorie", "Technique", "Abreviation", "Norme")

    ' --- Tableau A.9.1 ---
    s = "Graves|1,5 Vs|1,7 à 2,4;Graves sableuses|1,5 Vs|1,7 à 2,4;Sables graveleux|1,5 Vs|1,7 à 2,4;" & _
        "Sables grossiers|1,5 Vs|1,7 à 2,4;Sables moyens|1,5 Vs|1,7 à 2,4;Sables fins|1,5 Vs|1,7 à 2,4;" & _
        "Sables limoneux|1,5 à 2 Vs pour IRS - 1,5 Vs pour IGU|1,7 à 2,4;" & _
        "Limons|2 Vs pour IRS - 1,5 Vs pour IGU|1,7 à 2,4;" & _
        "Argiles|2,5 à 3 Vs pour IRS - 1,5 à 2 Vs pour IGU|1,7 à 2,4;" & _
        "Marnes|1,5 à 2 Vs pour couche compacte|1,7 à 2,4;" & _
        "Marno-calcaires|2 à 6 Vs ou plus si couche fracturée|1,7 à 2,4;" & _
        "Craie altérée ou fragmentée|1,1 à 1,5 Vs si couche finement fissurée|1,7 à 2,4;" & _
        "Rocher altéré ou fragmenté|2 Vs ou plus si couche fracturée|1,7 à 2,4"
    Placer ws, "Tableau A.9.1 - Quantité de coulis recommandée pour le scellement " & _
        "des micropieux", "Sols|Quantité usuelle de coulis à injecter Vi|Dosage coulis C/E", s, _
        "Vs : volume du scellement calculé à partir du diamètre de forage."

    NouveauGroupe ws, "2. FACTEURS PARTIELS, DE CORRÉLATION ET DE MODÈLE", 1
    ' --- Facteurs partiels de résistance ---
    s = "Pointe|" & g & "b|1.1|1;Fût (compression)|" & g & "s|1.1|1;" & _
        "Total / combiné (compression)|" & g & "t|1.1|1;Fût en traction|" & g & "s;t|1.15|1.05"
    Placer ws, "Tableaux C.2.3.1 et C.2.3.2 - Facteurs partiels de résistance " & _
        g & "R pour les pieux (ELU)", "Résistance|Symbole|Situations durables et transitoires|" & _
        "Situations accidentelles", s, _
        "Valeurs identiques pour les pieux foncés, forés et à la tarière continue (jeu R2)."
    s = "Fût en compression|" & g & "cr|0.9|1.1;Fût en traction (y compris micropieux)|" & _
        g & "s;cr|1.1|1.5"
    Placer ws, "Tableaux 14.2.1.1 et 14.2.1.2 - Facteurs partiels de résistance " & _
        g & "R pour les fondations profondes (ELS)", "Résistance|Symbole|" & _
        "Combinaisons caractéristiques|Combinaisons quasi permanentes", s, ""

    ' --- Facteurs de corrélation ---
    s = "XI1'|1.4|1.3|1.2|1.1|1;XI2'|1.4|1.2|1.05|1|1"
    Placer ws, "Tableau C.2.4.1 - Facteurs de corrélation " & ChrW(958) & _
        "' (essais de chargement statique, n = nombre de pieux testés)", _
        Replace("XI'|n = 1|n = 2|n = 3|n = 4|n >= 5", "XI", ChrW(958)), _
        Replace(s, "XI", ChrW(958)), ""
    s = "XI3'|1.4|1.35|1.33|1.31|1.29|1.27|1.25;XI4'|1.4|1.27|1.23|1.2|1.15|1.12|1.08"
    Placer ws, "Tableau C.2.4.2 - Facteurs de corrélation " & ChrW(958) & _
        "' (essais sur les sols, n = nombre de profils d'essais)", _
        Replace("XI'|n = 1|n = 2|n = 3|n = 4|n = 5|n = 7|n = 10", "XI", ChrW(958)), _
        Replace(s, "XI", ChrW(958)), ""

    ' --- Coefficients de modèle ---
    s = "Pieux de catégories 10, 15, 17, 18, 19 et 20|2|2|1.1|1.1"
    Placer ws, "Tableau F.2.1 - Coefficients de modèle - Méthode pressiométrique", _
        "Pieux|" & g & "R;d1 compression|" & g & "R;d1 traction|" & g & "R;d2 compression|" & _
        g & "R;d2 traction", s, g & "R;d1 : procédure du « pieu modèle » ; " & g & _
        "R;d2 : procédure du « modèle de terrain » (non utilisé pour le « pieu modèle »)."
    s = "Pieux de catégories 10, 15, 17, 18, 19 et 20|2|2|1.1|1.1"
    Placer ws, "Tableau G.2.1 - Coefficients de modèle - Méthode pénétrométrique", _
        "Pieux|" & g & "R;d1 compression|" & g & "R;d1 traction|" & g & "R;d2 compression|" & _
        g & "R;d2 traction", s, ""

    NouveauGroupe ws, "3. MÉTHODES DE CALCUL", 1
    NouveauGroupe ws, "Méthode pressiométrique (annexe F)", 2
    ' --- Méthode pressiométrique ---
    ' Catégories 17 et 18 : valeurs de la catégorie 1 (FS, foré simple)
    s = "17 - M1|1.1|1|1.8|1.5|1.6;18 - M2|1.1|1|1.8|1.5|1.6;" & _
        "19 - PIGU, MIGU|2.7|2.9|2.4|2.4|2.4;20 - PIRS, MIRS|3.4|3.8|3.1|3.1|3.1"
    Placer ws, "Tableau F.5.2.1 - Choix des valeurs de " & ChrW(945) & _
        " pieu-sol - Méthode pressiométrique", "Catégorie|" & SOLS5, s, _
        "Catégories 17 et 18 : valeurs de la catégorie 1 (FS, foré simple), technique la plus proche. " & _
        "BE, HBi, MIGU, PIGU, PIRS, MIRS : valeurs pour une injection stricte et soignée, " & _
        "à confirmer par les essais de conformité (section 8.9)."
    s = "Courbe|Q1|Q2|Q3|Q4|Q5;a|0.003|0.01|0.007|0.008|0.01;b|0.04|0.06|0.07|0.08|0.08;" & _
        "c|3.5|1.2|1.3|3|3"
    Placer ws, "Tableau F.5.2.2 - Paramètres a, b et c des courbes fsol - " & _
        "Méthode pressiométrique", "Type de sol|" & SOLS5, s, _
        "fsol = (a.pl* + b)(1 - exp(-c.pl*)), pl* en MPa."
    Placer ws, "Tableau F.5.2.3 - Valeurs maximales du frottement axial unitaire " & _
        "limite qs (kPa) - Méthode pressiométrique", "Catégorie|" & SOLS6, QsMax(), _
        "Catégories 17 et 18 : valeurs de la catégorie 1 (FS, foré simple), technique la plus proche. " & _
        "BAO, HB, PP vibrofoncés : abattement de 30 % sur qs."
    ' Catégories de sol (en-têtes du tableau qs max), utilisées par « Données du projet »
    ActiveWorkbook.Names.Add Name:="NF_Sols", RefersTo:="='" & ws.Name & "'!" & _
        mEntete.Offset(0, 1).Resize(1, mEntete.Columns.Count - 1).Address

    NouveauGroupe ws, "Méthode pénétrométrique (annexe G)", 2
    ' --- Méthode pénétrométrique ---
    ' Catégories 17 et 18 : valeurs de la catégorie 1 (FS, foré simple)
    s = "17 - M1|0.55|0.65|0.7|0.8|1.4|1.5;18 - M2|0.55|0.65|0.7|0.8|1.4|1.5;" & _
        "19 - PIGU, MIGU|1.35|1.6|2|1.1|2.25|2.25;20 - PIRS, MIRS|1.7|2.05|2.65|1.4|2.9|2.9"
    Placer ws, "Tableau G.5.2.1 - Choix des valeurs de " & ChrW(945) & _
        " pieu-sol - Méthode pénétrométrique", "Catégorie|" & SOLS6, s, _
        "Catégories 17 et 18 : valeurs de la catégorie 1 (FS, foré simple), technique la plus proche. " & _
        "Lignes des micropieux (catégories 17 à 20) seulement."
    s = "Courbe|Q1|Q2|Q3|Q2|Q2|Q2;a|0.0018|0.0015|0.0012|0.0015|0.0015|0.0015;" & _
        "b|0.1|0.1|0.1|0.1|0.1|0.1;c|0.4|0.25|0.15|0.25|0.25|0.25"
    Placer ws, "Tableau G.5.2.2 - Paramètres a, b et c des courbes fsol - " & _
        "Méthode pénétrométrique", "Type de sol|" & SOLS6, s, _
        "fsol = (a.qc + b)(1 - exp(-c.qc)), qc en MPa."
    Placer ws, "Tableau G.5.2.3 - Valeurs maximales du frottement axial unitaire " & _
        "limite qs (kPa) - Méthode pénétrométrique", "Catégorie|" & SOLS6, QsMax(), _
        "Mêmes valeurs que le tableau F.5.2.3."

    NouveauGroupe ws, "4. DURABILITÉ DES ARMATURES (NF EN 1993-5)", 1
    ' --- Perte d'épaisseur due à la corrosion (valeurs recommandées, mm) ---
    s = "Sols naturels non remaniés (sable, limon, argile, schiste)|0|0.3|0.6|0.9|1.2;" & _
        "Sols naturels pollués et sites industriels|0.15|0.75|1.5|2.25|3;" & _
        "Sols naturels agressifs (marécages, tourbe)|0.2|1|1.75|2.5|3.25;" & _
        "Remblais non compactés et non agressifs|0.18|0.7|1.2|1.7|2.2;" & _
        "Remblais non compactés et agressifs (cendres, scories)|0.5|2|3.25|4.5|5.75"
    Placer ws, "Tableau 4.1 - Perte d'épaisseur (mm) due à la corrosion des pieux et " & _
        "palplanches dans les sols, avec ou sans nappe phréatique", _
        "Durée d'utilisation requise|5 ans|25 ans|50 ans|75 ans|100 ans", s, _
        "Remblais compactés : valeurs divisées par 2. Valeurs à 5 et 25 ans mesurées, " & _
        "autres valeurs extrapolées. Valeurs recommandées, à vérifier avec l'annexe nationale."
    s = "Eau douce commune (rivière, canal) - zone de fort impact (ligne de flottaison)|0.15|0.55|0.9|1.15|1.4;" & _
        "Eau douce très polluée (égouts, effluents industriels) - zone de fort impact|0.3|1.3|2.3|3.3|4.3;" & _
        "Eau de mer en climat tempéré - zone de fort impact (basses eaux, éclaboussures)|0.55|1.9|3.75|5.6|7.5;" & _
        "Eau de mer en climat tempéré - zone d'immersion permanente ou de marnage|0.25|0.9|1.75|2.6|3.5"
    Placer ws, "Tableau 4.2 - Perte d'épaisseur (mm) due à la corrosion des pieux et " & _
        "palplanches en eau douce ou en eau de mer", _
        "Durée d'utilisation requise|5 ans|25 ans|50 ans|75 ans|100 ans", s, _
        "Valeurs à 5 et 25 ans mesurées, autres valeurs extrapolées. Valeurs recommandées, " & _
        "à vérifier avec l'annexe nationale."
    ' Synthèse des valeurs recommandées : environnements proposés dans « Données du
    ' projet » (perte d'épaisseur = rayon de corrosion de l'armature)
    s = "Sols naturels non remaniés (sable, limon, argile, schiste)|0|0.3|0.6|0.9|1.2;" & _
        "Sols naturels pollués et sites industriels|0.15|0.75|1.5|2.25|3;" & _
        "Sols naturels agressifs (marécages, tourbe)|0.2|1|1.75|2.5|3.25;" & _
        "Remblais non compactés et non agressifs|0.18|0.7|1.2|1.7|2.2;" & _
        "Remblais non compactés et agressifs (cendres, scories)|0.5|2|3.25|4.5|5.75;" & _
        "Remblais compactés et non agressifs|0.09|0.35|0.6|0.85|1.1;" & _
        "Remblais compactés et agressifs (cendres, scories)|0.25|1|1.63|2.25|2.88;" & _
        "Eau douce (rivière, canal) - zone de fort impact|0.15|0.55|0.9|1.15|1.4;" & _
        "Eau douce très polluée - zone de fort impact|0.3|1.3|2.3|3.3|4.3;" & _
        "Eau de mer en climat tempéré - zone de fort impact|0.55|1.9|3.75|5.6|7.5;" & _
        "Eau de mer en climat tempéré - zone d'immersion permanente ou de marnage|0.25|0.9|1.75|2.6|3.5"
    Placer ws, "Valeurs recommandées de la perte d'épaisseur (mm) due à la corrosion - " & _
        "rayon de corrosion selon la nature du terrain et la durée d'utilisation " & _
        "(NF EN 1993-5, tableaux 4.1 et 4.2)", _
        "Nature du terrain / environnement|5 ans|25 ans|50 ans|75 ans|100 ans", s, _
        "Remblais compactés : valeurs des remblais non compactés divisées par 2 (note du " & _
        "tableau 4.1). Valeur retenue dans « Données du projet » (caractéristiques de " & _
        "l'acier) : durée d'utilisation du projet x environnement de l'armature."

    NouveauGroupe ws, "5. RÉACTION DU SOL - MODULE DE RÉACTION Kf (ANNEXE I)", 1
    ' --- Coefficient rhéologique alpha (tableaux I.1.3.1 sols et I.1.3.2 rochers) :
    ' plages nommées NF_Rheo_* et NF_RheoRoc_* lues par « Données du projet » ---
    g = "0.666666666666667"
    s = "Tourbe|-|1|-|1|-|1;" & _
        "Argile|> 16|1|9 à 16|" & g & "|9 à 16|" & g & ";" & _
        "Limon|> 14|" & g & "|8 à 14|0.5|8 à 14|0.5;" & _
        "Sable|> 12|0.5|7 à 12|0.333333333333333|5 à 7|0.333333333333333;" & _
        "Grave|> 10|0.333333333333333|6 à 10|0.25|-|0.25"
    Placer ws, "Tableau H.2.1.1.1 - Coefficient rhéologique " & ChrW(945) & " des sols", _
        "Type de sol|Surconsolidé ou très serré : EM/pl*|" & ChrW(945) & _
        "|Normalement consolidé ou normalement serré : EM/pl*|" & ChrW(945) & _
        "|Surconsolidé altéré et remanié ou lâche : EM/pl*|" & ChrW(945), s, _
        "Type du sol déduit de la nature et du rapport EM/pl* de la couche molle ; " & ChrW(945) & _
        " retenu dans « Données du projet » (caractéristiques de la couche molle)."
    mDonnees.Columns(3).NumberFormat = "# ?/?"
    mDonnees.Columns(5).NumberFormat = "# ?/?"
    mDonnees.Columns(7).NumberFormat = "# ?/?"
    NommerColonnes "NF_Rheo", Array("Nature", "EMpl1", "Alpha1", "EMpl2", "Alpha2", "EMpl3", "Alpha3")
    s = "Rocher très peu fracturé|" & g & ";Rocher normal|0.5;Rocher très fracturé|0.333333333333333;" & _
        "Rocher très altéré|" & g
    Placer ws, "Tableau H.2.1.1.2 - Coefficient rhéologique " & ChrW(945) & " applicable aux rochers", _
        "Type de rocher|" & ChrW(945), s, ""
    mDonnees.Columns(2).NumberFormat = "# ?/?"
    NommerColonnes "NF_RheoRoc", Array("Nature", "Alpha")
    ' --- Module de réaction Kf (méthode pressiométrique) et durée des charges ---
    s = "B " & ChrW(8804) & " B0|Kf = 12 EM / [4/3 x (2,65)^" & ChrW(945) & " + " & ChrW(945) & "];" & _
        "B > B0|Kf = 12 EM / [4/3 x (B0/B) x (2,65 B/B0)^" & ChrW(945) & " + " & ChrW(945) & "];" & _
        "Diamètre de référence|B0 = 0,60 m;" & _
        "Charges de courte durée|Kf;" & _
        "Charges de longue durée|Kf / 2;" & _
        "Méthode pénétrométrique|Kf = " & ChrW(946) & " qc (courte durée), " & ChrW(946) & " qc / 2 (longue durée)"
    Placer ws, "Module linéique de réaction du sol Kf (annexe I)", "Condition|Expression", s, _
        "EM en MPa, B et B0 en m ; Kf en MPa. Durée des charges choisie dans « Données du projet » " & _
        "(caractéristiques de la fondation)."

    NouveauGroupe ws, "6. PARAMÈTRES DE SOLS", 1
    ' --- Ordre de grandeur des paramètres de sols (vérification de la butée) : plages
    ' nommées NF_ParamSol_* ; listes déroulantes gamma, c', phi' de « Données du
    ' projet » (tableau des couches) ---
    s = "Roche altérée / Enrochements|45|0|20;Gravier propre|40|0|19;" & _
        "Gravier limoneux ou argileux|35|0|20;Sable propre|35|0|19;Sable limoneux|30|0|20;" & _
        "Sable argileux|25|5|20;Limon|35|0|19;Limon argileux|30|15|19;Argile limoneuse|25|20|19;" & _
        "Argile|15|25|18"
    Placer ws, "Ordre de grandeur des paramètres de sols pour la vérification de la butée", _
        "Type de sol|" & ChrW(966) & "' (°)|c' (kPa)|" & ChrW(947) & " (kN/m3)", s, _
        "Valeurs indicatives, à remplacer par celles des essais quand elles existent. " & _
        "Proposées en listes déroulantes dans « Données du projet » (tableau des couches)."
    NommerColonnes "NF_ParamSol", Array("Type", "Phi", "C", "Gamma")

    NouveauGroupe ws, "7. COMBINAISONS D'ACTIONS (NF EN 1990)", 1
    ' --- Tableau A1.1 : coefficients psi pour les bâtiments, lus par « Calcul Portance »
    ' (psi1 et psi2 selon la catégorie du bâtiment) : plages NF_A11_* ---
    s = "A|Habitation, zones résidentielles|0.7|0.5|0.3;B|Bureaux|0.7|0.5|0.3;" & _
        "C|Lieux de réunion|0.7|0.7|0.6;D|Commerces|0.7|0.7|0.6;E|Stockage|1|0.9|0.8;" & _
        "F|Zone de trafic, véhicules <= 30 kN|0.7|0.7|0.6;" & _
        "G|Zone de trafic, véhicules de 30 à 160 kN|0.7|0.5|0.3;H|Toits|0|0|0"
    Placer ws, "Tableau A1.1 - Valeurs recommandées des coefficients " & ChrW(968) & _
        " pour les bâtiments (NF EN 1990)", "Catégorie|Charges d'exploitation|" & ChrW(968) & "0|" & _
        ChrW(968) & "1|" & ChrW(968) & "2", s, ""
    NommerColonnes "NF_A11", Array("Categorie", "Charges", "Psi0", "Psi1", "Psi2")
    ' --- Coefficients des combinaisons d'actions (tableaux A1.2(B), A1.3 et A1.4), lus
    ' par « Calcul Portance » (Vmax, Vmin) : plages NF_Comb_* ---
    s = "ELS caractéristique|6.14b (tableau A1.4)|1|1|1|-|0;" & _
        "ELS quasi permanent|6.16b (tableau A1.4)|1|1|1|" & ChrW(968) & "2|0;" & _
        "ELU fondamental|6.10 (tableau A1.2(B))|1.35|1|1.5|-|0;" & _
        "ELU accidentel|6.11b (tableau A1.3)|1|1|1|" & ChrW(968) & "1|1"
    Placer ws, "Coefficients des combinaisons d'actions (NF EN 1990)", "Combinaison|Expression|" & _
        ChrW(947) & "G,sup|" & ChrW(947) & "G,inf|" & ChrW(947) & "Q|" & ChrW(968) & " appliqué à Q|" & _
        ChrW(947) & "A", s, _
        "Vmax = " & ChrW(947) & "G,sup (Gmax + Geo + Gsn) + " & ChrW(947) & "Q " & ChrW(968) & " Qmax + " & _
        ChrW(947) & "A Amax ; Vmin = " & ChrW(947) & "G,inf (Gmin + Geo min) + " & ChrW(947) & "Q " & _
        ChrW(968) & " Qmin + " & ChrW(947) & "A Amin (+ eau). " & ChrW(968) & " selon la catégorie du " & _
        "bâtiment (tableau A1.1)."
    NommerColonnes "NF_Comb", Array("Combinaison", "Expression", "GammaGsup", "GammaGinf", "GammaQ", _
        "Psi", "GammaA")

    ' Largeurs : 1re colonne de chaque emplacement large (intitulés), colonnes de
    ' valeurs étroites, colonne vide entre deux tableaux
    ws.Columns("A").ColumnWidth = 3
    For c = 0 To NB_PAR_LIGNE - 1
        ws.Columns(2 + c * LARGEUR_EMPL).ColumnWidth = 32
        ws.Columns(3 + c * LARGEUR_EMPL).Resize(, LARGEUR_EMPL - 2).ColumnWidth = 12
        ws.Columns(1 + (c + 1) * LARGEUR_EMPL).ColumnWidth = 3
    Next c
    On Error Resume Next                     ' charte graphique : titres remplis, couleurs, police 10
    Application.Run "AppliquerCharte", ws, 0
    On Error GoTo Erreur
    AjusterTextes ws                      ' colonnes élargies pour la police de la charte
    ws.Activate
Fin:
    Application.ScreenUpdating = True
    Exit Sub
Erreur:
    MsgBox "Erreur pendant la création de la feuille « Tableaux NF P94-262 » : " & _
        Err.Description & " (n° " & Err.Number & ")", vbExclamation
    Resume Fin
End Sub


' Termine la rangée en cours et écrit un titre de groupe (niveau 1, grand, sur fond
' bleu) ou de sous-groupe (niveau 2, souligné) sur toute la largeur.
Private Sub NouveauGroupe(ws As Worksheet, titre As String, niveau As Long)
    If mEmpl > 0 Then mHaut = mBas
    mEmpl = 0
    mHaut = mHaut + 2                        ' deux lignes vides au-dessus du titre
    With ws.Range(ws.Cells(mHaut, 2), ws.Cells(mHaut, 1 + LARGEUR_EMPL * NB_PAR_LIGNE - 1))
        .Merge
        .Value = titre
        .Font.Bold = True
        If niveau = 1 Then
            .Font.Size = 13
            .Font.Color = RGB(255, 255, 255)
            .Interior.Color = COUL_TITRE
        Else                                  ' sous-groupe : rempli en Bleu Foncé (charte)
            .Font.Size = 11
            .Font.Color = RGB(255, 255, 255)
            .Interior.Color = 8139520
        End If
    End With
    mHaut = mHaut + 1                        ' titre collé au contenu
    mBas = mHaut
End Sub

' Place un tableau dans l'emplacement suivant de la rangée (3 par rangée)
Private Sub Placer(ws As Worksheet, titre As String, entetes As String, donnees As String, _
        note As String)
    Dim fin As Long
    fin = EcrireTableau(ws, mHaut, 2 + mEmpl * LARGEUR_EMPL, titre, entetes, donnees, note)
    If fin > mBas Then mBas = fin
    mEmpl = mEmpl + 1
    If mEmpl = NB_PAR_LIGNE Then
        mEmpl = 0
        mHaut = mBas
    End If
End Sub

' Nomme chaque colonne de données du dernier tableau écrit : prefixe_nom
' (ex. NF_A1_Technique), pour que les autres feuilles lisent les valeurs de la norme.
Private Sub NommerColonnes(prefixe As String, noms As Variant)
    Dim k As Long
    For k = 0 To UBound(noms)
        ActiveWorkbook.Names.Add Name:=prefixe & "_" & noms(k), RefersTo:="='" & _
            mDonnees.Worksheet.Name & "'!" & mDonnees.Columns(k + 1).Address
    Next k
End Sub

' Valeurs maximales du frottement axial unitaire limite qs en kPa (tableaux F.5.2.3
' et G.5.2.3, identiques), lignes des micropieux (catégories 17 à 20) ; catégories 17
' et 18 : valeurs de la catégorie 1 (FS, foré simple)
Private Function QsMax() As String
    QsMax = "17 - M1|90|90|90|200|170|200;18 - M2|90|90|90|200|170|200;19 - PIGU, MIGU|200|200|380|320|320|320;" & _
        "20 - PIRS, MIRS|200|200|440|440|440|500"
End Function

' Écrit un tableau à partir de la ligne r et de la colonne c0 : titre (gras,
' souligné, sur la largeur de l'emplacement, deux lignes vides au-dessus), ligne d'en-tête
' (colonnes séparées par « | »), lignes de données (lignes séparées par « ; »,
' colonnes par « | », nombres avec un point décimal) puis une note éventuelle en
' italique. Renvoie la ligne libre suivante (une ligne vide après le tableau).
Private Function EcrireTableau(ws As Worksheet, ByVal r As Long, c0 As Long, titre As String, _
        entetes As String, donnees As String, note As String) As Long
    Dim e As Variant, lignes As Variant, cols As Variant, i As Long, j As Long, debut As Long
    r = r + 2                                ' deux lignes vides au-dessus du titre

    With ws.Range(ws.Cells(r, c0), ws.Cells(r, c0 + LARGEUR_EMPL - 2))
        .Merge
        .Value = titre
        .Font.Bold = True
        .Font.Color = RGB(255, 255, 255)     ' titre du tableau rempli en Bleu Foncé (charte)
        .Interior.Color = 8139520
        .WrapText = True
        .VerticalAlignment = xlBottom
    End With
    If ws.Rows(r).RowHeight < 30 Then ws.Rows(r).RowHeight = 30   ' titre sur 2 lignes
    r = r + 1                                ' en-tête collé au titre
    debut = r
    e = Split(entetes, "|")
    For j = 0 To UBound(e)
        ws.Cells(r, c0 + j).Value = e(j)
    Next j
    With ws.Range(ws.Cells(r, c0), ws.Cells(r, c0 + UBound(e)))
        .Font.Bold = True
        .Interior.Color = COUL_ENTETE
        .HorizontalAlignment = xlCenter
    End With
    lignes = Split(donnees, ";")
    For i = 0 To UBound(lignes)
        r = r + 1
        cols = Split(lignes(i), "|")
        For j = 0 To UBound(cols)
            If j > 0 And EstNombre(CStr(cols(j))) Then
                ws.Cells(r, c0 + j).Value = Val(cols(j))      ' Val lit le point décimal
            Else
                ws.Cells(r, c0 + j).NumberFormat = "@"         ' texte (« 1 bis », « - »)
                ws.Cells(r, c0 + j).Value = cols(j)
            End If
        Next j
    Next i
    With ws.Range(ws.Cells(debut, c0), ws.Cells(r, c0 + UBound(e)))
        .Borders.LineStyle = xlContinuous
        .WrapText = True
        .VerticalAlignment = xlCenter
    End With
    ws.Range(ws.Cells(debut + 1, c0 + 1), ws.Cells(r, c0 + UBound(e))).HorizontalAlignment = xlCenter
    Set mEntete = ws.Range(ws.Cells(debut, c0), ws.Cells(debut, c0 + UBound(e)))
    Set mDonnees = ws.Range(ws.Cells(debut + 1, c0), ws.Cells(r, c0 + UBound(e)))
    If note <> "" Then
        r = r + 1
        With ws.Range(ws.Cells(r, c0), ws.Cells(r, c0 + LARGEUR_EMPL - 2))
            .Merge
            .Value = note
            .Font.Italic = True
            .Font.Size = 9
            .WrapText = True
            .RowHeight = 24
        End With
    End If
    EcrireTableau = r + 2
End Function

' Vrai si le texte est un nombre écrit avec un point décimal (« 1.15 », « 90 »)
Private Function EstNombre(t As String) As Boolean
    Dim i As Long, c As String
    If t = "" Then Exit Function
    For i = 1 To Len(t)
        c = Mid(t, i, 1)
        If Not (c Like "[0-9]" Or c = ".") Then Exit Function
    Next i
    EstNombre = True
End Function

' Textes trop serrés avec la police de la charte (plus large que Calibri) : colonnes
' utilisées élargies de 15 % ; graphiques et images replacés sur leur cellule d'origine
Private Sub AjusterTextes(ws As Worksheet)
    Dim c As Range, sh As Shape, cel() As Range, k As Long
    On Error Resume Next
    If ws.Shapes.Count > 0 Then
        ReDim cel(1 To ws.Shapes.Count)
        For k = 1 To ws.Shapes.Count
            Set cel(k) = ws.Shapes(k).TopLeftCell
        Next k
    End If
    For Each c In ws.UsedRange.Columns
        If Not c.EntireColumn.Hidden Then c.ColumnWidth = Application.WorksheetFunction.Min(255, c.ColumnWidth * 1.15)
    Next c
    For k = 1 To ws.Shapes.Count
        If Not cel(k) Is Nothing Then ws.Shapes(k).Left = cel(k).Left
    Next k
    On Error GoTo 0
End Sub
