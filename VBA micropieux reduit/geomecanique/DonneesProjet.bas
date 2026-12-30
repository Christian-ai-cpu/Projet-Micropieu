Attribute VB_Name = "DonneesProjet"
Option Explicit
Private Const COUL_TITRE As Long = 5898259
Private Const COUL_ENTETE As Long = 11371036
Private Const COUL_SAISIE As Long = 8964355
Private Const COUL_SOUS_TITRE As Long = 8964355
Private Const COUL_CALCUL As Long = 16777215
Private Const NOM_FEUILLE As String = "Données du projet"
Private Const CELLULE_PHASE As String = "C11"
Private Const LIGNE_FONDATION As Long = 17
Public Const LIGNE_DONNEES_FONDATION As Long = 41
Public Const LIGNE_TN As Long = 37
Public Const CELLULE_CATEGORIE_BAT As String = "C18"
Public Const CELLULE_TYPE_DDC As String = "C21"
Public Const CELLULE_NB_MP_DDC As String = "C22"
Public Const CELLULE_METHODE As String = "D45"
Public Const LIGNE_COUCHE_MOLLE As Long = 72
Public Const CELLULE_NB_COUCHES As String = "C51"
Public Const LIGNE_COUCHES As Long = 53
Public Const MAX_COUCHES As Long = 15
Public Const LIGNE_PIEU As Long = 87
Public Const NB_DIAMETRES As Long = 4
Public Const LIGNE_DIAMETRES As Long = LIGNE_PIEU + 15
Public Const LIGNE_CE As Long = LIGNE_PIEU + 19
Private Const ABREVIATIONS As String = "M1|M2|PIGU, MIGU|PIRS, MIRS"
Public Const LIGNE_COULIS As Long = LIGNE_PIEU + 32
Public Const LIGNE_ACIER As Long = LIGNE_PIEU + 40
Private Const TYPES_ARMATURE As String = "Tube N80,Barre HA,Barre GEWI"
Private Const TUBES As String = "Ø60.3 x 5 mm,Ø60.3 x 5.5 mm,Ø73 x 5.5 mm,Ø73 x 7.5 mm,Ø73 x 10 mm," & "Ø88.9 x 6.5 mm,Ø88.9 x 8 mm,Ø88.9 x 9 mm,Ø88.9 x 9.5 mm,Ø88.9 x 11.5 mm,Ø101.6 x 9 mm," & "Ø101.6 x 12.5 mm,Ø114.3 x 7 mm,Ø114.3 x 9 mm,Ø114.3 x 12 mm,Ø127 x 8 mm,Ø127 x 9 mm," & "Ø127 x 12 mm,Ø139.7 x 8 mm,Ø139.7 x 9 mm,Ø139.7 x 10.5 mm,Ø139.7 x 12 mm,Ø152.4 x 9 mm," & "Ø168.3 x 10 mm,Ø168.3 x 11.5 mm,Ø177.8 x 10.4 mm,Ø177.8 x 12.5 mm,Ø193.7 x 12.7 mm," & "Ø219 x 8 mm,Ø244 x 10 mm,Ø273 x 9.5 mm"
Private Const BARRES As String = "Barre HA B400 Ø20,Barre HA B400 Ø25,Barre HA B400 Ø32," & "Barre HA B400 Ø40,Barre HA B500 Ø20,Barre HA B500 Ø25,Barre HA B500 Ø32,Barre HA B500 Ø40"
Private Const GEWI As String = "GEWI Ø16|16|201|500;GEWI Ø20|20|314|500;GEWI Ø25|25|491|500;" & "GEWI Ø28|28|616|500;GEWI Ø32|32|804|500;GEWI Ø40|40|1257|500;GEWI Ø50|50|1963|500;" & "GEWI Ø63.5|63.5|3167|555;GEWI Ø75|75|4418|500;" & "GEWI Plus Ø18|18|254|670;GEWI Plus Ø22|22|380|670;GEWI Plus Ø25|25|491|670;" & "GEWI Plus Ø28|28|616|670;GEWI Plus Ø30|30|707|670;GEWI Plus Ø35|35|962|670;" & "GEWI Plus Ø43|43|1452|670;GEWI Plus Ø57.5|57.5|2597|670;GEWI Plus Ø63.5|63.5|3167|670;" & "GEWI Plus Ø75|75|4418|670;" & "DYWIDAG Ø26.5|26.5|552|950;DYWIDAG Ø32|32|804|950;DYWIDAG Ø36|36|1018|950;" & "DYWIDAG Ø40|40|1257|950;DYWIDAG Ø47.5|47.5|1735|950;DYWIDAG Ø57.5|57.5|2581|835;" & "DYWIDAG Ø65|65|3331|835;DYWIDAG Ø75|75|4418|835"
Private Const DUREES As String = "5,25,50,75,100"
Private Const ENVIRONNEMENTS As String = "Sols naturels non remaniés (sable / limon / argile / schiste)," & "Sols naturels pollués et sites industriels,Sols naturels agressifs (marécages / tourbe)," & "Remblais non compactés et non agressifs,Remblais non compactés et agressifs (cendres / scories)," & "Eau douce (rivière / canal) - zone de fort impact,Eau douce très polluée - zone de fort impact," & "Eau de mer en climat tempéré - zone de fort impact," & "Eau de mer en climat tempéré - zone d'immersion permanente ou de marnage," & "Remblais compactés et non agressifs,Remblais compactés et agressifs (cendres / scories)"
Private Const PERTES As String = "0,0.3,0.6,0.9,1.2;0.15,0.75,1.5,2.25,3;0.2,1,1.75,2.5,3.25;" & "0.18,0.7,1.2,1.7,2.2;0.5,2,3.25,4.5,5.75;0.15,0.55,0.9,1.15,1.4;0.3,1.3,2.3,3.3,4.3;" & "0.55,1.9,3.75,5.6,7.5;0.25,0.9,1.75,2.6,3.5;0.09,0.35,0.6,0.85,1.1;0.25,1,1.63,2.25,2.88"
Private Const RHO_CIMENT As Double = 3.1
Public Const PLATINES As String = "Platine carrée 150 x 150 mm - ép. 15 mm," & "Platine carrée 150 x 150 mm - ép. 20 mm,Platine carrée 200 x 200 mm - ép. 20 mm," & "Platine carrée 200 x 200 mm - ép. 25 mm,Platine carrée 250 x 250 mm - ép. 25 mm," & "Platine carrée 250 x 250 mm - ép. 30 mm,Platine carrée 300 x 300 mm - ép. 30 mm," & "Platine carrée 300 x 300 mm - ép. 40 mm,Platine carrée 350 x 350 mm - ép. 40 mm," & "Platine carrée 350 x 350 mm - ép. 50 mm,Platine carrée 400 x 400 mm - ép. 50 mm," & "Platine carrée 400 x 400 mm - ép. 60 mm,Platine carrée 500 x 500 mm - ép. 80 mm"
Private Const NUANCES As String = "S235,S275,S355,S450,S275N,S275NL,S355N,S355NL," & "S420N,S420NL,S460N,S460NL,S275M,S275ML,S355M,S355ML,S420M,S420ML,S460M,S460ML"
Private Const NUANCES_FY As String = "235,275,355,440,275,275,355,355,420,420,460,460," & "275,275,355,355,420,420,460,460"
Private Const NUANCES_FU As String = "360,430,510,550,390,390,490,490,520,520,540,540," & "370,370,470,470,520,520,540,540"
Private Const NUANCES_FY80 As String = "215,255,335,410,255,255,335,335,390,390,430,430," & "255,255,335,335,390,390,430,430"
Private Const NUANCES_FU80 As String = "360,410,470,550,370,370,470,470,520,520,540,540," & "360,360,450,450,500,500,530,530"
Public Const TYPES_SOLLICITATION As String = "a - Sollicitations permanentes en tête dominantes," & "b - Poussées latérales du sol dominantes,c - Sollicitations de courte durée en tête dominantes," & "d - Sollicitations accidentelles très brèves en tête dominantes"
Private Const CATEGORIES_RHEO As String = "I - surconsolidé ou très serré," & "II - normalement consolidé ou normalement serré,III - sous-consolidé altéré et remanié ou lâche"
Private Const NATURES_SOL As String = "Tourbe,Argile,Limon,Sable,Grave,Rocher très peu fracturé," & "Rocher normal,Rocher très fracturé,Rocher très altéré"
Public Const CATEGORIES_SOL As String = "Argiles et limons," & "Sols intermédiaires (sable limoneux / sable argileux / argile sableuse)," & "Sables et graves,Craies,Marnes et calcaires marneux,Roches"
Public Sub CreerDonneesProjet()
    Dim ws As Worksheet, r As Long, normes As Variant, lc As Long, lm As Long, lp As Long, zc As String, neg As String, dn As String
    Dim la As Long, c As String
    Application.ScreenUpdating = False
    Application.EnableEvents = False
    On Error Resume Next
    Set ws = ActiveWorkbook.Worksheets(NOM_FEUILLE)
    On Error GoTo 0
    If ws Is Nothing Then
        Set ws = ActiveWorkbook.Worksheets.Add(Before:=ActiveWorkbook.Worksheets(1))
        ws.Name = NOM_FEUILLE
    End If
    ws.Cells.Clear
    ws.Rows.Hidden = False
    ws.Rows("1:2").RowHeight = 30
    With ws.Range("H1:I1")
        .Merge
        .Value = "Numéro du projet"
        .Font.Italic = True
        .Font.Size = 9
        .HorizontalAlignment = xlRight
        .VerticalAlignment = xlBottom
    End With
    With ws.Range("H2:I2")
        .Merge
        .Font.Bold = True
        .Font.Size = 16
        .HorizontalAlignment = xlCenter
        .VerticalAlignment = xlCenter
        .Interior.Color = COUL_SAISIE
        .BorderAround xlContinuous, xlMedium
    End With
    With ws.Range("B3:I3")
        .Merge
        .Value = "HYPOTHÈSES GÉNÉRALES"
        .Font.Bold = True
        .Font.Color = RGB(255, 255, 255)
        .Font.Size = 14
        .Interior.Color = COUL_TITRE
        .HorizontalAlignment = xlCenter
        .VerticalAlignment = xlCenter
    End With
    ws.Rows(3).RowHeight = 24
    ws.Range("G4").Value = "Date :"
    ws.Range("G4").HorizontalAlignment = xlRight
    With ws.Range("H4:I4")
        .Merge
        .Value = Date
        .NumberFormat = "dd/mm/yyyy"
        .HorizontalAlignment = xlCenter
        .Interior.Color = COUL_SAISIE
        .Borders(xlEdgeBottom).LineStyle = xlDot
    End With
    ws.Rows(4).RowHeight = 22
    With ws.Range("B7:I7")
        .Merge
        .Value = "SYNTHÈSE DU PROJET"
        .Font.Bold = True
        .Font.Size = 12
        .Font.Color = COUL_TITRE
        .Interior.Color = COUL_ENTETE
        .HorizontalAlignment = xlCenter
        .VerticalAlignment = xlCenter
        .BorderAround xlContinuous, xlThin
    End With
    ws.Rows(7).RowHeight = 22
    ws.Range("B8:B11").Value = Application.Transpose(Array("Nom du projet :", "Lieu :", "Maître d'ouvrage :", "Phase du projet :"))
    For r = 8 To 11
        With ws.Range("C" & r & ":F" & r)
            .Merge
            .Interior.Color = COUL_SAISIE
            .HorizontalAlignment = xlLeft
            .VerticalAlignment = xlCenter
            .Borders(xlEdgeBottom).LineStyle = xlDot
        End With
    Next r
    ws.Rows("8:11").RowHeight = 22
    Liste ws.Range(CELLULE_PHASE), "G2-AVP,G2-PRO,G3,G4,G5,Maîtrise d'œuvre"
    ws.Range(CELLULE_PHASE).HorizontalAlignment = xlLeft
    SousTitre ws, 15, "Caractérisation générale de l'ouvrage"
    ws.Range("B16:B20").Value = Application.Transpose(Array("Type d'ouvrage", "Type de fondation", "Catégorie de bâtiment", "Altitude", "Zone de sismicité"))
    Liste ws.Range("C16"), "Bâtiment,Pont"
    Liste ws.Range("C17"), "Micropieux"
    ws.Range("C17").Value = "Micropieux"
    Liste ws.Range("C18"), "A,B,C1,C2,C3,C4,C5,D1,D2,E1,E2,F,G"
    Liste ws.Range("C19"), "<=1000 m,>1000 m"
    Liste ws.Range("C20"), "1,2,3,4,5"
    ws.Range("B21:B22").Value = Application.Transpose(Array("Descente de charges", "Nombre de micropieux (DDC combinée)"))
    Liste ws.Range(CELLULE_TYPE_DDC), "DDC élémentaire,DDC combinée"
    ws.Range(CELLULE_NB_MP_DDC).Value = 1
    ws.Range(CELLULE_NB_MP_DDC).Validation.Add xlValidateWholeNumber, xlValidAlertStop, xlBetween, "1", "500"
    SousTitre ws, 24, "Références normatives"
    ws.Range("B25:D25").Value = Array("Référence", "Date", "Intitulé")
    normes = Array( Array("NF EN 1990", "mars 2003", "Eurocode 0 - Bases de calcul des structures"), Array("NF EN 1992-1-1", "octobre 2005", "Eurocode 2 - Calcul des structures en béton - Partie 1-1 : règles générales et règles pour les bâtiments"), Array("NF P22-311-1", "octobre 2005", "Eurocode 3 (NF EN 1993-1-1) - Calcul des structures en acier - Partie 1-1 : règles générales et règles pour les bâtiments"), Array("NF P94-251-1", "juin 2005", "Eurocode 7 (NF EN 1997-1) - Calcul géotechnique - Partie 1 : règles générales"), Array("NF P94-262", "juillet 2012", "Justification des ouvrages géotechniques - Norme d'application nationale de l'Eurocode 7 - Fondations profondes"), Array("NF P94-262/A1", "juillet 2018", "Justification des ouvrages géotechniques - Fondations profondes - Amendement A1 (additif 2018 à la NF P94-262)"), Array("NF EN 14199", "2015", _
            "Exécution des travaux géotechniques spéciaux - Micropieux"), Array("NF EN 1998-1", "septembre 2005", "Eurocode 8 - Calcul des structures pour leur résistance aux séismes - Partie 1 : règles générales, actions sismiques et règles pour les bâtiments"), Array("NF EN 1998-5", "septembre 2005", "Eurocode 8 - Partie 5 : fondations, ouvrages de soutènement et aspects géotechniques"))
    For r = 0 To UBound(normes)
        ws.Range("B" & 26 + r & ":D" & 26 + r).Value = normes(r)
    Next r
    For r = 25 To 34
        ws.Range("D" & r & ":I" & r).Merge
    Next r
    ws.Range("B36").Value = "Référentiel altimétrique"
    ws.Range("B37").Value = "Niveau du terrain naturel"
    Liste ws.Range("D36"), "NGF-IGN69,NGF-IGN78,NVP,IGN,Local"
    ws.Range("D37").NumberFormat = "0.00"
    ws.Range("E37").Formula = "=IF(D36=""Local"",""m/TN"",""m ""&D36)"
    ws.Range("D36:E37").HorizontalAlignment = xlCenter
    ws.Range("B36:C36").Merge
    ws.Range("B37:C37").Merge
    lm = LIGNE_DONNEES_FONDATION
    SousTitre ws, lm, "Données de la fondation existante"
    ws.Range("B" & lm + 1 & ":B" & lm + 5).Value = Application.Transpose(Array( "Cote de l'arase supérieure de la fondation", "Base du micropieu", "Présence de nappe phréatique", "Méthode de sondage", "Niveau de l'eau (affiché si nappe phréatique)"))
    ws.Range("E" & lm + 1 & ":E" & lm + 2).Formula = "=$E$" & LIGNE_TN
    ws.Range("E" & lm + 5).Value = "m"
    ws.Range("D" & lm + 1 & ":D" & lm + 2 & ",D" & lm + 5).NumberFormat = "0.00"
    ws.Range("D" & lm + 1 & ":E" & lm + 5).HorizontalAlignment = xlCenter
    ws.Range("D" & lm + 1 & ":D" & lm + 2).Interior.Color = COUL_SAISIE
    Liste ws.Range("D" & lm + 3), "Non,Oui"
    Liste ws.Range("D" & lm + 4), "Méthode pressiométrique,Méthode pénétrométrique," & "Essais de chargement statique"
    For r = lm + 1 To lm + 5
        ws.Range("B" & r & ":C" & r).Merge
    Next r
    r = LIGNE_COUCHE_MOLLE
    zc = LIGNE_COUCHES & ":$"
    neg = "((($O$" & zc & "O$" & LIGNE_COUCHES + MAX_COUCHES - 1 & "=""Oui"")+($D$" & zc & "D$" & LIGNE_COUCHES + MAX_COUCHES - 1 & "=""Neutralisé""))>0)"
    dn = "LOOKUP(2,1/" & neg & ",ROW($O$" & zc & "O$" & LIGNE_COUCHES + MAX_COUCHES - 1 & ")-" & LIGNE_COUCHES - 1 & ")"
    SousTitre ws, r - 1, "Caractéristiques de la couche molle"
    ws.Range("B" & r & ":B" & r + 10).Value = Application.Transpose(Array( "Nom de la couche molle", "Frottement négligé : épaisseur des terrains neutralisés", "Couche molle : module", "Pression limite pl*", "Rapport EM / pl*", "Couche molle : épaisseur D", "Sol rocheux", "Nature du sol", "Type de sol (1 à 3) d'après EM/pl*", "Catégorie du sol (d'après EM/pl*)", "Coefficient rhéologique " & ChrW(945)))
    ws.Range("B" & r + 2).Formula = "=IF(" & CELLULE_METHODE & "=""Méthode pénétrométrique""," & """Couche molle : résistance de pointe qc"",""Couche molle : module pressiométrique EM"")"
    ws.Range("E" & r & ":E" & r + 10).Value = Application.Transpose(Array("", "m", "MPa", "MPa", "", "m", "", "", "", "", ""))
    ws.Range("D" & r).Formula = "=IFERROR(INDEX($C$" & zc & "C$" & LIGNE_COUCHES + MAX_COUCHES - 1 & "," & dn & ")&"""",""-"")"
    ws.Range("D" & r + 1).Formula = "=SUMPRODUCT(--" & neg & ",$G$" & zc & "G$" & LIGNE_COUCHES + MAX_COUCHES - 1 & ")"
    ws.Range("D" & r + 2).Formula = "=IFERROR(INDEX(IF(" & CELLULE_METHODE & "=""Méthode pénétrométrique""," & "$K$" & zc & "K$" & LIGNE_COUCHES + MAX_COUCHES - 1 & ",$J$" & zc & "J$" & LIGNE_COUCHES + MAX_COUCHES - 1 & ")," & dn & "),"""")"
    ws.Range("D" & r + 3).Formula = "=IFERROR(INDEX($H$" & zc & "H$" & LIGNE_COUCHES + MAX_COUCHES - 1 & "," & dn & "),"""")"
    ws.Range("D" & r + 4).Formula = "=IFERROR(D" & r + 2 & "/D" & r + 3 & ","""")"
    ws.Range("D" & r + 5).Formula = "=D" & r + 1
    Liste ws.Range("D" & r + 6), "Non,Oui"
    Liste ws.Range("D" & r + 7), NATURES_SOL
    ws.Range("D" & r + 7).Value = "Argile"
    ws.Range("D" & r + 8).Formula = "=IF(D" & r + 7 & "=""Tourbe"",2,IFERROR(IF(D" & r + 4 & ">CHOOSE(MATCH(D" & r + 7 & ",{""Argile"",""Limon"",""Sable"",""Grave""},0),16,14,12,10),1," & "IF(D" & r + 4 & ">=CHOOSE(MATCH(D" & r + 7 & ",{""Argile"",""Limon"",""Sable"",""Grave""},0),9,8,7,6),2," & "IF(D" & r + 7 & "=""Grave"",2,3))),2))"
    ws.Range("D" & r + 9).Formula = "=IF(OR(D" & r + 6 & "=""Oui"",LEFT(D" & r + 7 & ",6)=""Rocher""),""-""," & "INDEX({""" & Replace(CATEGORIES_RHEO, ",", """,""") & """},D" & r + 8 & "))"
    ws.Range("D" & r + 10).Formula = "=IFERROR(IF(OR(D" & r + 6 & "=""Oui"",LEFT(D" & r + 7 & ",6)=""Rocher"")," & "INDEX(NF_RheoRoc_Alpha,MATCH(D" & r + 7 & ",NF_RheoRoc_Nature,0)),INDEX(CHOOSE(D" & r + 8 & ",NF_Rheo_Alpha1,NF_Rheo_Alpha2,NF_Rheo_Alpha3),MATCH(D" & r + 7 & ",NF_Rheo_Nature,0)))," & "IFERROR(IF(OR(D" & r + 6 & "=""Oui"",LEFT(D" & r + 7 & ",6)=""Rocher""),CHOOSE(MATCH(D" & r + 7 & ",{""Rocher très peu fracturé"",""Rocher normal""," & """Rocher très fracturé"",""Rocher très altéré""},0),2/3,1/2,1/3,2/3)," & "INDEX({1,1,1;1,0.6667,0.6667;0.6667,0.5,0.5;0.5,0.3333,0.3333;0.3333,0.25,0.25},MATCH(D" & r + 7 & ",{""Tourbe"",""Argile"",""Limon"",""Sable"",""Grave""},0),D" & r + 8 & ")),""""))"
    ws.Range("D" & r + 1 & ":D" & r + 5 & ",D" & r + 10).NumberFormat = "0.00"
    ws.Range("D" & r & ":E" & r + 10).HorizontalAlignment = xlCenter
    ws.Range("D" & r & ":D" & r + 5 & ",D" & r + 8 & ":D" & r + 10).Interior.Color = COUL_CALCUL
    ws.Range("D" & r + 6 & ":D" & r + 7).Interior.Color = COUL_SAISIE
    For r = LIGNE_COUCHE_MOLLE To LIGNE_COUCHE_MOLLE + 10
        ws.Range("B" & r & ":C" & r).Merge
    Next r
    SousTitre ws, LIGNE_COUCHES - 3, "Données géotechniques"
    ws.Range("B" & LIGNE_COUCHES - 2).Value = "Nombre de couches"
    With ws.Range(CELLULE_NB_COUCHES)
        .Value = 3
        .Validation.Delete
        .Validation.Add xlValidateWholeNumber, xlValidAlertStop, xlBetween, "1", CStr(MAX_COUCHES)
        .Validation.ErrorMessage = "Entrer un nombre de couches entre 1 et " & MAX_COUCHES & "."
        .HorizontalAlignment = xlCenter
    End With
    ws.Range("B" & LIGNE_COUCHES - 1 & ":P" & LIGNE_COUCHES - 1).Value = Array("N° de couche", "Nom de couche", "Catégorie de sol (NF P94-262)", "Courbe fsol (NF P94-262)", "Prof. bas", "Épaisseur (m)", "Pression limite pl* (MPa)", "Pression de fluage pf* (MPa)", "Module pressiométrique EM (MPa)", "Résistance de pointe qc (MPa)", "Poids volumique " & ChrW(947) & " (kN/m3)", "Cohésion c' (kPa)", "Angle de frottement " & ChrW(966) & "' (°)", "Terrain neutralisé", "Prise comme couche d'ancrage")
    ws.Range("F" & LIGNE_COUCHES - 1).Formula = "=""Prof. bas (""&$E$" & LIGNE_TN & "&"")"""
    For r = LIGNE_COUCHES To LIGNE_COUCHES + MAX_COUCHES - 1
        ws.Range("B" & r).Value = r - LIGNE_COUCHES + 1
        ws.Range("C" & r).Validation.Delete
        Liste ws.Range("D" & r), CATEGORIES_SOL & ",Neutralisé"
        ws.Range("D" & r).ClearContents
        ws.Range("E" & r).Validation.Delete
        ws.Range("E" & r).Formula = FormuleCourbe("D" & r)
        ws.Range("E" & r).Interior.Color = COUL_CALCUL
        If r = LIGNE_COUCHES Then
            ws.Range("G" & r).Formula = "=IF(F" & r & "="""","""",ABS(F" & r & "))"
        Else
            ws.Range("G" & r).Formula = "=IF(F" & r & "="""","""",ABS(F" & r & "-F" & r - 1 & "))"
        End If
        ListeLibre ws.Range("L" & r), "18,19,20", "Poids volumique " & ChrW(947) & " (kN/m3)"
        ListeLibre ws.Range("M" & r), "0,5,15,20,25", "Cohésion c' (kPa)"
        ListeLibre ws.Range("N" & r), "15,25,30,35,40,45", "Angle de frottement " & ChrW(966) & "' (°)"
        Liste ws.Range("O" & r), "Non,Oui"
        Liste ws.Range("P" & r), "Non,Oui"
    Next r
    lc = LIGNE_COUCHES + MAX_COUCHES - 1
    ws.Range("F" & LIGNE_COUCHES & ":K" & lc).NumberFormat = "0.00"
    ws.Range("L" & LIGNE_COUCHES & ":N" & lc).NumberFormat = "0.0"
    ws.Range("O" & LIGNE_COUCHES & ":P" & lc).NumberFormat = "General"
    ws.Range("B" & LIGNE_COUCHES & ":P" & lc).HorizontalAlignment = xlCenter
    lp = LIGNE_PIEU
    SousTitre ws, lp - 1, "Caractéristiques de la fondation"
    ws.Range("B" & lp & ":B" & lp + 25).Value = Application.Transpose(Array( "Type de pieu - technique de mise en oeuvre (NF P94-262, tableau A.1)", "Diamètre constant", "Incliné", "Angle d'inclinaison sur la verticale (°)", "Espacement minimal entre micropieux du projet d (m)", "Prise en compte de l'effet de groupe (Oui si d < 3 B)", "Nombre de lignes de pieux m", "Nombre de pieux par ligne n", "Norme de référence", "Classe de la fondation", "Catégorie de la fondation", "Abréviation du type de pieu (NF P94-262, tableau A.1)", "Mode de fonctionnement", "Prise en compte de la résistance de pointe", "Type de mise en oeuvre", "Diamètre B0 (m)", "Diamètre B1 (m)", "Diamètre B2 (m)", "Diamètre B3 (m)", "Coefficient d'efficacité Ce (NF P94-262, J.2)", "Conditions en tête de la fondation", "Essai de contrôle", _
        "Durée d'utilisation de l'ouvrage (ans)", "Type de sollicitation (courbe de réaction)", "Largeur de référence B0 pour la réaction du sol (m)", "Durée des charges pour le calcul de Kf (courte durée : Kf ; longue durée : Kf / 2)"))
    ListeLongue ws.Range("D" & lp), TypesPieux(), "Pieux NF P94-262"
    ws.Range("D" & lp).Value = Split(TypesPieux(), ",")(0)
    Liste ws.Range("D" & lp + 1), "Oui,Non"
    Liste ws.Range("D" & lp + 2), "Non,Oui"
    ws.Range("D" & lp + 3).NumberFormat = "0.0"
    ws.Range("D" & lp + 4).NumberFormat = "0.00"
    ws.Range("D" & lp + 5).Formula = "=IF(AND(N(D" & lp + 4 & ")>0,N(D" & lp + 15 & ")>0),IF(D" & lp + 4 & "<3*D" & lp + 15 & ",""Oui"",""Non""),""Non"")"
    ws.Range("D" & lp + 6 & ":D" & lp + 7).NumberFormat = "0"
    c = "D" & lp + 10
    ws.Range(c).Formula = "=IFERROR(MATCH(D" & lp & ",{""" & Replace(TypesPieux(), ",", """,""") & """},0)+16,"""")"
    ws.Range("D" & lp + 8).Formula = "=IF(" & c & "="""","""",""NF EN 1536 / 14199 / 12699"")"
    ws.Range("D" & lp + 9).Formula = "=IF(" & c & "="""","""",IF(" & c & "<=18,""1 bis"",""8""))"
    ws.Range("D" & lp + 11).Formula = FormuleAbreviation(lp)
    Liste ws.Range("D" & lp + 12), "Compression,Traction"
    ws.Range("D" & lp + 13).Formula = "=IF(" & c & "="""","""",""Non"")"
    ws.Range("D" & lp + 14).Formula = "=IF(" & c & "="""","""",""Pieu foré"")"
    For r = 0 To NB_DIAMETRES - 1
        With ws.Range("D" & LIGNE_DIAMETRES + r)
            .NumberFormat = "0.000"
            If r > 0 Then
                .Validation.Delete
                .Validation.Add xlValidateCustom, xlValidAlertStop, , "=OR(D" & LIGNE_DIAMETRES + r & "="""",D" & LIGNE_DIAMETRES + r & ">D" & LIGNE_DIAMETRES + r - 1 & ")"
                .Validation.ErrorMessage = "Chaque diamètre doit être supérieur au précédent."
            End If
        End With
    Next r
    ws.Range("D" & LIGNE_CE).Formula = "=IF(D" & lp + 5 & "<>""Oui"",1,IF(OR(N(D" & lp + 6 & ")=0,N(D" & lp + 7 & ")=0),"""",IF(D" & lp + 4 & "/D" & lp + 15 & "<1,""-"",1-(1-(1+D" & lp + 4 & "/D" & lp + 15 & ")/4)*(2-(1/D" & lp + 6 & "+1/D" & lp + 7 & ")))))"
    ws.Range("D" & LIGNE_CE).NumberFormat = "0.00"
    Liste ws.Range("D" & lp + 20), "Libre en tête,Encastré en tête"
    Liste ws.Range("D" & lp + 21), "Non,Oui"
    Liste ws.Range("D" & lp + 22), DUREES
    ws.Range("D" & lp + 22).Value = 50
    Liste ws.Range("D" & lp + 23), TYPES_SOLLICITATION
    ws.Range("D" & lp + 24).Value = 0.6
    ws.Range("D" & lp + 24).NumberFormat = "0.000"
    Liste ws.Range("D" & lp + 25), "Longue durée,Courte durée"
    ws.Range("D" & lp + 25).Value = "Longue durée"
    ws.Range("D" & lp & ":D" & lp + 25).HorizontalAlignment = xlCenter
    For r = lp To lp + 25
        ws.Range("B" & r & ":C" & r).Merge
    Next r
    la = lp + 26
    With ws.Range("B" & la + 2 & ":I" & la + 2)
        .Merge
        .Value = "HYPOTHÈSES RELATIVES AUX MATÉRIAUX CONSTITUTIFS DES FONDATIONS PROFONDES"
        .Font.Bold = True
        .Font.Color = COUL_TITRE
        .Font.Size = 14
        .HorizontalAlignment = xlCenter
    End With
    SousTitre ws, la + 5, "Caractéristiques du coulis de ciment"
    ws.Range("B" & la + 6 & ":B" & la + 9).Value = Application.Transpose(Array( "Rapport eau / ciment E/C du coulis", "Dosage en ciment du coulis C", "Masse volumique du coulis = C (1 + E/C)", "Résistance du coulis à 28 jours fc28"))
    ws.Range("E" & la + 6 & ":E" & la + 9).Value = Application.Transpose(Array("", "kg/m3", "kN/m3", "MPa"))
    ws.Range("D" & la + 6).Value = 0.45
    ws.Range("D" & la + 7).Value = Round(1000 / (1 / RHO_CIMENT + 0.45), 0)
    ws.Range("D" & la + 8).Formula = "=IF(OR(N(D" & la + 6 & ")=0,N(D" & la + 7 & ")=0),""""," & "D" & la + 7 & "*(1+D" & la + 6 & ")*9.81/1000)"
    ws.Range("D" & la + 9).Value = 25
    ws.Range("D" & la + 6).NumberFormat = "0.00"
    ws.Range("D" & la + 7).NumberFormat = "0"
    ws.Range("D" & la + 8 & ":D" & la + 9).NumberFormat = "0.00"
    SousTitre ws, LIGNE_ACIER - 1, "Caractéristiques de l'acier"
    ws.Range("B" & LIGNE_ACIER & ":B" & LIGNE_ACIER + 21).Value = Application.Transpose(Array( "Type d'armature", "Désignation de l'armature", "Diamètre extérieur (tube) ou nominal (barre)", "Épaisseur e", "Diamètre intérieur", "Section d'acier As", "Module de Young E", "Limite d'élasticité fyk", "Coefficient " & ChrW(947) & "s - combinaison ELU fondamentale", "Coefficient " & ChrW(947) & "s - combinaison accidentelle", "Coefficient " & ChrW(947) & "s - combinaison sismique", "Durée d'utilisation du projet", "Environnement de l'armature (NF EN 1993-5, tableaux 4.1 et 4.2)", "Rayon de corrosion (perte d'épaisseur due à la corrosion, selon la durée et l'environnement)", "Épaisseur résiduelle du tube (e - perte) ou diamètre résiduel de la barre (d - 2 x perte)", "Platine d'appui (liaison fondation / structure, NF EN 1993-1-8)", "Épaisseur t de la platine", _
        "Nuance de l'acier de la platine (NF EN 10025-2, -3, -4)", "Limite d'élasticité fy (NF EN 1993-1-1, tableau 3.1, selon t)", "Résistance ultime à la traction fu (NF EN 1993-1-1, tableau 3.1, selon t)", "Coefficient partiel " & ChrW(947) & "M0 (NF EN 1993-1-1, 6.1)", "Coefficient partiel " & ChrW(947) & "M2 (NF EN 1993-1-8, tableau 2.1)"))
    ws.Range("E" & LIGNE_ACIER + 2 & ":E" & LIGNE_ACIER + 21).Value = Application.Transpose(Array( "mm", "mm", "mm", "mm²", "MPa", "MPa", "", "", "", "ans", "", "mm", "mm", "", "mm", "", "MPa", "MPa", "", ""))
    Liste ws.Range("D" & LIGNE_ACIER), TYPES_ARMATURE
    ws.Range("D" & LIGNE_ACIER + 2 & ":D" & LIGNE_ACIER + 4).NumberFormat = "0.0"
    ws.Range("D" & LIGNE_ACIER + 5 & ":D" & LIGNE_ACIER + 7).NumberFormat = "0"
    ws.Range("D" & LIGNE_ACIER + 8 & ":D" & LIGNE_ACIER + 10).Value = Application.Transpose(Array(1.15, 1, 1))
    ws.Range("D" & LIGNE_ACIER + 8 & ":D" & LIGNE_ACIER + 10).NumberFormat = "0.00"
    ws.Range("D" & LIGNE_ACIER + 11).Formula = "=D" & LIGNE_PIEU + 22
    ListeLongue ws.Range("D" & LIGNE_ACIER + 12), ENVIRONNEMENTS, "Environnements NF EN 1993-5"
    ws.Range("D" & LIGNE_ACIER + 13).Formula = "=IFERROR(INDEX({" & PERTES & "},MATCH(D" & LIGNE_ACIER + 12 & ",{""" & Replace(ENVIRONNEMENTS, ",", """,""") & """},0),MATCH(D" & LIGNE_ACIER + 11 & ",{" & DUREES & "},0)),"""")"
    ws.Range("D" & LIGNE_ACIER + 14).Formula = "=IF(OR(D" & LIGNE_ACIER + 13 & "="""",D" & LIGNE_ACIER + 2 & "=""""),"""",IF(D" & LIGNE_ACIER & "=""Tube N80"",D" & LIGNE_ACIER + 3 & "-D" & LIGNE_ACIER + 13 & ",D" & LIGNE_ACIER + 2 & "-2*D" & LIGNE_ACIER + 13 & "))"
    ws.Range("D" & LIGNE_ACIER + 13 & ":D" & LIGNE_ACIER + 14).NumberFormat = "0.00"
    ws.Rows(LIGNE_ACIER + 14).Hidden = True
    ListeLongue ws.Range("D" & LIGNE_ACIER + 15), PLATINES, "Platines NF EN 1993-1-8"
    ws.Range("D" & LIGNE_ACIER + 15).Value = Split(PLATINES, ",")(2)
    ws.Range("D" & LIGNE_ACIER + 16).Formula = "=IFERROR(--SUBSTITUTE(TRIM(MID(D" & LIGNE_ACIER + 15 & ",FIND(""ép."",D" & LIGNE_ACIER + 15 & ")+3,10)),"" mm"",""""),"""")"
    Liste ws.Range("D" & LIGNE_ACIER + 17), NUANCES
    ws.Range("D" & LIGNE_ACIER + 17).Value = "S355"
    ws.Range("D" & LIGNE_ACIER + 18).Formula = FormuleNuanceEp(NUANCES_FY, NUANCES_FY80, LIGNE_ACIER + 17, LIGNE_ACIER + 16)
    ws.Range("D" & LIGNE_ACIER + 19).Formula = FormuleNuanceEp(NUANCES_FU, NUANCES_FU80, LIGNE_ACIER + 17, LIGNE_ACIER + 16)
    ws.Range("D" & LIGNE_ACIER + 20 & ":D" & LIGNE_ACIER + 21).Value = Application.Transpose(Array(1, 1.25))
    ws.Range("D" & LIGNE_ACIER + 16).NumberFormat = "0"
    ws.Range("D" & LIGNE_ACIER + 20 & ":D" & LIGNE_ACIER + 21).NumberFormat = "0.00"
    ws.Range("D" & la + 6 & ":E" & LIGNE_ACIER + 21).HorizontalAlignment = xlCenter
    For r = la + 6 To LIGNE_ACIER + 21
        If r <= la + 9 Or r >= LIGNE_ACIER Then ws.Range("B" & r & ":C" & r).Merge
    Next r
    With ws.Range("B16:C22,B25:I34,B36:E37,B" & LIGNE_COUCHES - 2 & ":C" & LIGNE_COUCHES - 2 & ",B" & LIGNE_COUCHES - 1 & ":P" & lc & ",B" & lm + 1 & ":E" & lm + 5 & ",B" & LIGNE_COUCHE_MOLLE & ":E" & LIGNE_COUCHE_MOLLE + 10 & ",B" & lp & ":D" & lp + 25 & ",B" & la + 6 & ":E" & la + 9 & ",B" & LIGNE_ACIER & ":E" & LIGNE_ACIER + 21)
        .Borders.LineStyle = xlContinuous
        .VerticalAlignment = xlCenter
        .WrapText = True
    End With
    ws.Range("B25:I25,B" & LIGNE_COUCHES - 1 & ":P" & LIGNE_COUCHES - 1).Font.Bold = True
    ws.Range("B25:I25,B" & LIGNE_COUCHES - 1 & ":P" & LIGNE_COUCHES - 1).Interior.Color = COUL_ENTETE
    ws.Range("B" & LIGNE_COUCHES - 1 & ":P" & LIGNE_COUCHES - 1).HorizontalAlignment = xlCenter
    ws.Range("D" & lp & ":D" & lp + 4 & ",D" & lp + 6 & ":D" & lp + 7 & ",D" & lp + 12 & ",D" & lp + 15 & ":D" & lp + 18 & ",D" & lp + 20 & ":D" & lp + 25).Interior.Color = COUL_SAISIE
    ws.Range("D" & lp + 5 & ",D" & lp + 8 & ":D" & lp + 11 & ",D" & lp + 13 & ":D" & lp + 14 & ",D" & LIGNE_CE).Interior.Color = COUL_CALCUL
    ws.Range("C16:C22,D36:D37," & CELLULE_NB_COUCHES & ",D" & la + 6 & ":D" & la + 7 & ",D" & la + 9 & ",D" & LIGNE_ACIER & ":D" & LIGNE_ACIER + 1 & ",D" & LIGNE_ACIER + 8 & ":D" & LIGNE_ACIER + 10 & ",D" & LIGNE_ACIER + 12 & ",D" & LIGNE_ACIER + 15 & ",D" & LIGNE_ACIER + 17 & ",D" & LIGNE_ACIER + 20 & ":D" & LIGNE_ACIER + 21).Interior.Color = COUL_SAISIE
    ws.Range("D" & la + 8 & ",D" & LIGNE_ACIER + 2 & ":D" & LIGNE_ACIER + 7 & ",D" & LIGNE_ACIER + 11 & ":D" & LIGNE_ACIER + 14 & ",D" & LIGNE_ACIER + 16 & ",D" & LIGNE_ACIER + 18 & ":D" & LIGNE_ACIER + 19).Interior.Color = COUL_CALCUL
    ws.Columns("A").ColumnWidth = 3
    ws.Columns("B").ColumnWidth = 30
    ws.Columns("C").ColumnWidth = 40
    ws.Columns("D").ColumnWidth = 28
    ws.Columns("E:P").ColumnWidth = 14
    ws.Rows("25:" & LIGNE_ACIER + 21).AutoFit
    On Error Resume Next
    Application.Run "UnitesDansValeurs", ws, LIGNE_DONNEES_FONDATION + 1, LIGNE_ACIER + 21
    FormatsCotes ws
    Application.Run "AppliquerCharte", ws, 16
    On Error GoTo 0
    AjusterTextes ws
    AjusterCellulesDonnees ws
    InsererLogo ws
    DessinerSchemas ws
    EtendreEntete ws
    BorduresColonneE ws
    AfficherTypeFondation ws
    AfficherCouches ws
    AfficherMethode ws
    AfficherOptionsPieu ws
    AfficherNappe ws
    MajArmature ws
    ws.Rows(LIGNE_ACIER + 14).Hidden = True
    ws.Rows(22).Hidden = (CStr(ws.Range(CELLULE_TYPE_DDC).Value) <> "DDC combinée")
    On Error Resume Next
    Application.Run "MettreAJourIndices"
    On Error GoTo 0
    ws.Activate
    Application.EnableEvents = True
    Application.ScreenUpdating = True
End Sub
Private Sub MajCouches(ws As Worksheet, zone As Range)
    Dim c As Range, t As String
    For Each c In zone.Cells
        If c.Column = 3 And VarType(c.Value) = vbString Then
            t = Trim(c.Value)
            If t <> "" Then c.Value = UCase(Left(t, 1)) & Mid(t, 2)
            c.HorizontalAlignment = xlCenter
        ElseIf c.Column = 4 And CStr(c.Value) = "Neutralisé" Then
            ws.Range("O" & c.Row).Value = "Oui"
        End If
    Next c
End Sub
Public Sub ChangementDonnees(ws As Worksheet, Target As Range)
    Dim f As Worksheet
    On Error Resume Next
    Application.Run "MarquerVerificationARecreer"
    On Error GoTo Fin
    Application.EnableEvents = False
    If Not Intersect(Target, ws.Range(CELLULE_PHASE)) Is Nothing Then AfficherTypeFondation ws
    If Not Intersect(Target, ws.Range("D" & LIGNE_DONNEES_FONDATION + 3)) Is Nothing Then AfficherNappe ws
    If Not Intersect(Target, ws.Range("D" & LIGNE_TN - 1)) Is Nothing Then FormatsCotes ws
    If Not Intersect(Target, ws.Range(CELLULE_NB_COUCHES)) Is Nothing Then AfficherCouches ws
    If Not Intersect(Target, ws.Range(CELLULE_TYPE_DDC & ":" & CELLULE_NB_MP_DDC)) Is Nothing Then
        ws.Rows(22).Hidden = (CStr(ws.Range(CELLULE_TYPE_DDC).Value) <> "DDC combinée")
        On Error Resume Next
        Application.Run "ActualiserVerificationProfondeur"
        On Error GoTo Fin
    End If
    If Not Intersect(Target, ws.Range("C" & LIGNE_COUCHES & ":D" & LIGNE_COUCHES + MAX_COUCHES - 1)) Is Nothing Then MajCouches ws, Intersect(Target, ws.Range("C" & LIGNE_COUCHES & ":D" & LIGNE_COUCHES + MAX_COUCHES - 1))
    If Not Intersect(Target, ws.Range("D" & LIGNE_ACIER)) Is Nothing Then MajArmature ws
    If Not Intersect(Target, ws.Range("D" & LIGNE_ACIER + 1)) Is Nothing Then MajAcier ws
    If Not Intersect(Target, Union(ws.Range("D" & LIGNE_PIEU + 2), ws.Range("D" & LIGNE_PIEU + 4), ws.Range("D" & LIGNE_DIAMETRES))) Is Nothing Then AfficherOptionsPieu ws
    If Not Intersect(Target, ws.Range("D" & LIGNE_PIEU + 2 & ":D" & LIGNE_PIEU + 3)) Is Nothing Then
        On Error Resume Next
        Application.Run "AppliquerInclinaisonDonnees"
        On Error GoTo Fin
    End If
    If Not Intersect(Target, Union(ws.Range(CELLULE_NB_COUCHES), ws.Range("F" & LIGNE_COUCHES & ":F" & LIGNE_COUCHES + MAX_COUCHES - 1), ws.Range("D" & LIGNE_COUCHES & ":D" & LIGNE_COUCHES + MAX_COUCHES - 1), ws.Range("O" & LIGNE_COUCHES & ":O" & LIGNE_COUCHES + MAX_COUCHES - 1))) Is Nothing Then
        On Error Resume Next
        Application.Run "ActualiserPas"
        On Error GoTo Fin
    End If
    If Not Intersect(Target, Union(ws.Range("D" & LIGNE_PIEU + 4), ws.Range("D" & LIGNE_DIAMETRES))) Is Nothing Then
        On Error Resume Next
        Application.Run "AfficherGroupe"
        On Error GoTo Fin
    End If
    If Not Intersect(Target, ws.Range(CELLULE_METHODE)) Is Nothing Then
        AfficherMethode ws
        On Error Resume Next
        Application.Run "ActualiserCalculVerification"
        On Error GoTo Fin
    End If
    If Not Intersect(Target, ws.Range("D" & LIGNE_DIAMETRES & ":D" & LIGNE_DIAMETRES + NB_DIAMETRES - 1)) Is Nothing Then
        On Error Resume Next
        Application.Run "ActualiserCalculVerification"
        On Error GoTo Fin
    End If
    If Not Intersect(Target, ws.Range("D" & LIGNE_DONNEES_FONDATION + 3)) Is Nothing Then
        On Error Resume Next
        For Each f In ws.Parent.Worksheets
            If TrouverLigneMatrice(f) > 0 Then Application.Run "ConstruireMatrice", f
        Next f
        Application.Run "ActualiserVerificationProfondeur"
    End If
    If Not Intersect(Target, Union(ws.Range("D" & LIGNE_TN), ws.Range("D" & LIGNE_DONNEES_FONDATION + 1 & ":D" & LIGNE_DONNEES_FONDATION + 5), ws.Range(CELLULE_NB_COUCHES), ws.Range("C" & LIGNE_COUCHES & ":P" & LIGNE_COUCHES + MAX_COUCHES - 1), ws.Range("D" & LIGNE_PIEU & ":D" & LIGNE_PIEU + 25), ws.Range("D" & LIGNE_ACIER & ":D" & LIGNE_ACIER + 17))) Is Nothing Then DessinerSchemas ws
Fin:
    Application.EnableEvents = True
End Sub
Private Sub AjusterCellulesDonnees(ws As Worksheet)
    Dim c As Range, vis As Range, w() As Double, k As Long
    On Error Resume Next
    ReDim w(1 To ws.UsedRange.Columns.Count)
    For k = 1 To ws.UsedRange.Columns.Count
        w(k) = ws.UsedRange.Columns(k).ColumnWidth
    Next k
    Set vis = ws.UsedRange.SpecialCells(xlCellTypeVisible)
    If Not vis Is Nothing Then
        vis.EntireColumn.AutoFit
        vis.EntireRow.AutoFit
    End If
    For k = 1 To ws.UsedRange.Columns.Count
        Set c = ws.UsedRange.Columns(k)
        If Not c.EntireColumn.Hidden Then
            If c.ColumnWidth < w(k) Then c.ColumnWidth = w(k)
            If c.ColumnWidth > 60 Then c.ColumnWidth = 60
        End If
    Next k
    On Error GoTo 0
End Sub
Public Sub AfficherNappe(ws As Worksheet)
    ws.Rows(LIGNE_DONNEES_FONDATION + 5).Hidden = (CStr(ws.Range("D" & LIGNE_DONNEES_FONDATION + 3).Value) <> "Oui")
End Sub
Public Sub AfficherOptionsPieu(ws As Worksheet)
    ws.Rows(LIGNE_PIEU + 3).Hidden = (ws.Range("D" & LIGNE_PIEU + 2).Value <> "Oui")
    ws.Rows(LIGNE_PIEU + 6).Resize(2).Hidden = (CStr(ws.Range("D" & LIGNE_PIEU + 5).Value) <> "Oui")
End Sub
Public Sub AfficherMethode(ws As Worksheet)
    Dim m As String
    m = CStr(ws.Range(CELLULE_METHODE).Value)
    ws.Columns("H:J").Hidden = (m = "Méthode pénétrométrique")
    ws.Columns("K").Hidden = (m = "Méthode pressiométrique")
End Sub
Public Sub AfficherCouches(ws As Worksheet)
    Dim nb As Long
    nb = Val(ws.Range(CELLULE_NB_COUCHES).Value)
    If nb < 1 Then nb = 1
    If nb > MAX_COUCHES Then nb = MAX_COUCHES
    ws.Rows(LIGNE_COUCHES).Resize(MAX_COUCHES).Hidden = False
    If nb < MAX_COUCHES Then ws.Rows(LIGNE_COUCHES + nb).Resize(MAX_COUCHES - nb).Hidden = True
End Sub
Private Function FormuleNuance(valeurs As String, ligne As Long) As String
    FormuleNuance = "=INDEX({" & valeurs & "},MATCH(D" & ligne & ",{""" & Replace(NUANCES, ",", """,""") & """},0))"
End Function
Private Function FormuleNuanceEp(v40 As String, v80 As String, ligne As Long, ligneT As Long) As String
    Dim t As String
    t = "D" & ligneT
    FormuleNuanceEp = "=IF(" & t & "="""",""""," & "IF(" & t & ">80,""t > 80 mm"",IF(" & t & "<=40," & Mid(FormuleNuance(v40, ligne), 2) & "," & Mid(FormuleNuance(v80, ligne), 2) & ")))"
End Function
Public Sub MajArmature(ws As Worksheet)
    Dim typ As String, liste As String, t As Variant, k As Long
    typ = CStr(ws.Range("D" & LIGNE_ACIER).Value)
    Select Case typ
        Case "Tube N80": liste = TUBES
        Case "Barre HA": liste = BARRES
        Case Else
            t = Split(GEWI, ";")
            For k = 0 To UBound(t)
                liste = liste & IIf(k > 0, ",", "") & Split(t(k), "|")(0)
            Next k
    End Select
    ListeLongue ws.Range("D" & LIGNE_ACIER + 1), liste, "Armatures " & typ
    ws.Rows(LIGNE_ACIER + 3).Resize(2).Hidden = (typ <> "Tube N80")
    MajAcier ws
End Sub
Public Sub MajAcier(ws As Worksheet)
    Dim typ As String, nom As String, p As Long, t As Variant, k As Long, a As Long
    a = LIGNE_ACIER
    typ = CStr(ws.Range("D" & a).Value)
    nom = CStr(ws.Range("D" & a + 1).Value)
    p = InStr(nom, "Ø")
    ws.Range("D" & a + 2 & ":D" & a + 7).ClearContents
    If p = 0 Then Exit Sub
    Select Case typ
        Case "Tube N80"
            ws.Range("D" & a + 2).Value = Val(Mid(nom, p + 1))
            ws.Range("D" & a + 3).Value = Val(Mid(nom, InStr(p, nom, "x") + 1))
            ws.Range("D" & a + 4).Formula = "=D" & a + 2 & "-2*D" & a + 3
            ws.Range("D" & a + 5).Formula = "=PI()*(D" & a + 2 & "^2-D" & a + 4 & "^2)/4"
            ws.Range("D" & a + 6).Value = 210000
            ws.Range("D" & a + 7).Value = 560
        Case "Barre HA"
            ws.Range("D" & a + 2).Value = Val(Mid(nom, p + 1))
            ws.Range("D" & a + 5).Formula = "=PI()*D" & a + 2 & "^2/4"
            ws.Range("D" & a + 6).Value = 200000
            ws.Range("D" & a + 7).Value = IIf(InStr(nom, "B400") > 0, 400, 500)
        Case Else
            t = Split(GEWI, ";")
            For k = 0 To UBound(t)
                If Split(t(k), "|")(0) = nom Then
                    ws.Range("D" & a + 2).Value = Val(Split(t(k), "|")(1))
                    ws.Range("D" & a + 5).Value = Val(Split(t(k), "|")(2))
                    ws.Range("D" & a + 6).Value = 205000
                    ws.Range("D" & a + 7).Value = Val(Split(t(k), "|")(3))
                    Exit For
                End If
            Next k
    End Select
End Sub
Private Function FormuleAbreviation(lp As Long) As String
    FormuleAbreviation = "=IFERROR(INDEX({""" & Replace(ABREVIATIONS, "|", """,""") & """},MATCH(D" & lp & ",{""" & Replace(TypesPieux(), ",", """,""") & """},0)),"""")"
End Function
Private Function TypesPieux() As String
    Dim s As String
    s = "Micropieu type I"
    s = s & ",Micropieu type II"
    s = s & ",Pieu ou micropieu injecté mode IGU - type III"
    s = s & ",Pieu ou micropieu injecté mode IRS - type IV"
    TypesPieux = s
End Function
Public Sub AfficherTypeFondation(ws As Worksheet)
    ws.Rows(LIGNE_FONDATION).Hidden = (ws.Range(CELLULE_PHASE).Value <> "G5")
End Sub
Public Sub InsererLogo(ws As Worksheet)
    Dim zone As Range, f As String, sh As Shape, ext As Variant, k As Long, nom As Variant
    Set zone = ws.Range("B1:B2")
    On Error Resume Next
    For k = ws.Shapes.Count To 1 Step -1
        If ws.Shapes(k).Name = "LogoGeoskills" Then ws.Shapes(k).Delete
    Next k
    zone.UnMerge
    zone.ClearContents
    zone.Borders.LineStyle = xlNone
    f = ChercherLogo(DossierClasseur())
    If f = "" Then
        Set sh = Nothing
        For k = 1 To ws.Parent.Worksheets.Count
            If Not ws.Parent.Worksheets(k) Is ws Then
                Set sh = ws.Parent.Worksheets(k).Shapes("LogoGeoskills")
                If Not sh Is Nothing Then Exit For
            End If
        Next k
        If Not sh Is Nothing Then
            ws.Activate
            sh.CopyPicture xlScreen, xlPicture
            zone.Cells(1, 1).Select
            ws.Paste
            Set sh = ws.Shapes(ws.Shapes.Count)
            If Not sh Is Nothing Then f = "(copie)"
        End If
    End If
    If f <> "" And f <> "(copie)" Then
        Set sh = Nothing
        Set sh = ws.Shapes.AddPicture(f, msoFalse, msoTrue, zone.Left, zone.Top, -1, -1)
        If sh Is Nothing Then f = ""
    End If
    If f <> "" Then
        sh.Name = "LogoGeoskills"
        sh.LockAspectRatio = msoTrue
        If sh.Width > 1.8 * sh.Height And zone.Height < 60 Then
            ws.Rows("1:2").RowHeight = 30
            sh.Left = zone.Left: sh.Top = zone.Top
        End If
        sh.Height = zone.Height - 6
        If sh.Width > zone.Width - 6 Then sh.Width = zone.Width - 6
        sh.Left = zone.Left + 3
        sh.Top = zone.Top + (zone.Height - sh.Height) / 2
        sh.Placement = xlMove
    Else
        With zone
            .Merge
            .Value = "Logo GEOSKILLS" & vbLf & "(logo_officiel.png dans le dossier du classeur)"
            .Font.Italic = True
            .Font.Size = 8
            .Font.Color = COUL_TITRE
            .HorizontalAlignment = xlCenter
            .VerticalAlignment = xlCenter
            .WrapText = True
            .BorderAround xlDash, xlThin, , COUL_TITRE
        End With
    End If
    On Error GoTo 0
End Sub
Public Function DossierClasseur() As String
    Dim p As String, v As Variant, k As Long, i As Long, reste As String
    p = ActiveWorkbook.Path
    If LCase(Left(p, 4)) <> "http" Then DossierClasseur = p: Exit Function
    For Each v In Array("OneDriveCommercial", "OneDrive", "OneDriveConsumer")
        If Environ(CStr(v)) <> "" Then
            k = InStr(1, p, "/Documents/", vbTextCompare)
            If k > 0 Then
                reste = Mid(p, k + Len("/Documents/"))
            Else
                k = InStr(9, p, "/")
                If k > 0 Then k = InStr(k + 1, p, "/")
                If k > 0 Then reste = Mid(p, k + 1)
            End If
            reste = Replace(reste, "/", Application.PathSeparator)
            reste = Replace(reste, "%20", " ")
            If Len(Dir(Environ(CStr(v)) & Application.PathSeparator & reste, vbDirectory)) > 0 Then
                DossierClasseur = Environ(CStr(v)) & Application.PathSeparator & reste
                Exit Function
            End If
        End If
    Next v
End Function
Public Function ChercherLogo(ByVal d As String) As String
    Dim nom As Variant, ext As Variant, f As String, autre As String
    On Error Resume Next
    If d = "" Then GoTo Integre
    For Each nom In Array("logo_officiel", "logo_officiel_geoskills", "logo_geoskills_officiel")
        For Each ext In Array("png", "jpg", "jpeg")
            f = d & Application.PathSeparator & nom & "." & ext
            If Len(Dir(f)) > 0 Then ChercherLogo = f: Exit Function
        Next ext
    Next nom
    For Each ext In Array("png", "jpg", "jpeg")
        f = Dir(d & Application.PathSeparator & "*logo*." & ext)
        Do While f <> ""
            If InStr(1, f, "geoskills", vbTextCompare) > 0 And InStr(1, f, "officiel", vbTextCompare) = 0 Then
                If autre = "" Then autre = d & Application.PathSeparator & f
            Else
                ChercherLogo = d & Application.PathSeparator & f: Exit Function
            End If
            f = Dir()
        Loop
    Next ext
    ChercherLogo = autre
    If autre <> "" Then Exit Function
Integre:
    ChercherLogo = ""
    ChercherLogo = CStr(Application.Run("EcrireLogoIntegre"))
End Function
Public Sub InsererLogoDonnees()
    InsererLogo ActiveWorkbook.Worksheets(NOM_FEUILLE)
End Sub
Private Sub ListeLibre(c As Range, choix As String, titre As String)
    c.Validation.Delete
    c.Validation.Add xlValidateList, xlValidAlertInformation, , choix
    With c.Validation
        .ShowError = False
        .InputTitle = Left(titre, 32)
        .InputMessage = "Choisir dans la liste ou saisir une valeur. Ordres de grandeur : " & "« Tableaux NF P94-262 », paramètres de sols pour la vérification de la butée."
        .ShowInput = True
    End With
End Sub
Private Function FormuleCourbe(sol As String) As String
    Dim r6 As String
    r6 = "MATCH(" & sol & ",{""" & Replace(CATEGORIES_SOL, ",", """,""") & """},0)"
    FormuleCourbe = "=IFERROR(IF(" & CELLULE_METHODE & "=""Méthode pénétrométrique""," & "IFERROR(INDEX(NF_G_5_2_2,1," & r6 & "),CHOOSE(" & r6 & ",""Q1"",""Q2"",""Q3"",""Q2"",""Q2"",""Q2""))," & "IFERROR(INDEX(NF_F_5_2_2,1,CHOOSE(" & r6 & ",1,1,2,3,4,5)),CHOOSE(" & r6 & ",""Q1"",""Q1"",""Q2"",""Q3"",""Q4"",""Q5""))),"""")"
End Function
Private Sub SousTitre(ws As Worksheet, ligne As Long, texte As String)
    With ws.Range("B" & ligne)
        .Value = UCase(texte)
        .Font.Bold = True
        .Font.Underline = xlUnderlineStyleSingle
        .Font.Size = 12
        .Font.Color = COUL_SOUS_TITRE
    End With
End Sub
Private Sub Liste(c As Range, choix As String)
    c.Validation.Delete
    c.Validation.Add xlValidateList, xlValidAlertStop, , choix
    c.Value = Split(choix, ",")(0)
    c.HorizontalAlignment = xlCenter
End Sub
Private Sub ListeLongue(c As Range, choix As String, nom As String)
    Dim wl As Worksheet, wb As Workbook, t As Variant, col As Long
    If Len(choix) <= 255 Then
        Liste c, choix
        Exit Sub
    End If
    Set wb = c.Worksheet.Parent
    On Error Resume Next
    Set wl = wb.Worksheets("Listes")
    On Error GoTo 0
    If wl Is Nothing Then
        Set wl = wb.Worksheets.Add(After:=wb.Worksheets(wb.Worksheets.Count))
        wl.Name = "Listes"
        wl.Visible = xlSheetHidden
        c.Worksheet.Activate
    End If
    col = 1
    Do While wl.Cells(1, col).Value <> "" And wl.Cells(1, col).Value <> nom
        col = col + 1
    Loop
    t = Split(choix, ",")
    wl.Columns(col).ClearContents
    wl.Cells(1, col).Value = nom
    wl.Cells(2, col).Resize(UBound(t) + 1, 1).Value = Application.Transpose(t)
    c.Validation.Delete
    c.Validation.Add xlValidateList, xlValidAlertStop, , "=Listes!" & wl.Cells(2, col).Resize(UBound(t) + 1, 1).Address
    c.Value = t(0)
End Sub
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
Public Sub DessinerSchemas(ws As Worksheet)
    Dim k As Long, ecran As Boolean
    ecran = Application.ScreenUpdating
    Application.ScreenUpdating = False
    On Error Resume Next
    For k = ws.Shapes.Count To 1 Step -1
        If Left(ws.Shapes(k).Name, 7) = "Schema_" Then ws.Shapes(k).Delete
    Next k
    On Error GoTo 0
    On Error Resume Next
    SchemaProfil ws
    SchemaPlan ws
    SchemaPlatine ws
    On Error GoTo 0
    Application.ScreenUpdating = ecran
End Sub
Public Sub DessinerSchemasDonnees()
    DessinerSchemas ActiveWorkbook.Worksheets(NOM_FEUILLE)
End Sub
Private Function SchNum(v As Variant) As Double
    If IsError(v) Then Exit Function
    If IsEmpty(v) Then Exit Function
    If IsNumeric(v) Then SchNum = CDbl(v) Else SchNum = Val(Replace(CStr(v), ",", "."))
End Function
Private Function SchRect(ws As Worksheet, nom As String, x As Double, y As Double, w As Double, h As Double, fond As Long, Optional trait As Long = -1, Optional ovale As Boolean = False) As Shape
    Dim s As Shape
    Set s = ws.Shapes.AddShape(IIf(ovale, msoShapeOval, msoShapeRectangle), x, y, Application.WorksheetFunction.Max(w, 1), Application.WorksheetFunction.Max(h, 1))
    s.Name = "Schema_" & nom
    s.Fill.ForeColor.RGB = fond
    If trait < 0 Then
        s.Line.Visible = msoFalse
    Else
        s.Line.ForeColor.RGB = trait
        s.Line.Weight = 0.75
    End If
    s.Placement = xlMove
    Set SchRect = s
End Function
Private Function SchLigne(ws As Worksheet, nom As String, x1 As Double, y1 As Double, x2 As Double, y2 As Double, couleur As Long, epaisseur As Double, Optional tirets As Boolean = False) As Shape
    Dim s As Shape
    Set s = ws.Shapes.AddLine(x1, y1, x2, y2)
    s.Name = "Schema_" & nom
    s.Line.ForeColor.RGB = couleur
    s.Line.Weight = epaisseur
    If tirets Then s.Line.DashStyle = msoLineDash
    s.Placement = xlMove
    Set SchLigne = s
End Function
Private Sub SchTexte(ws As Worksheet, nom As String, x As Double, y As Double, w As Double, texte As String, Optional taille As Double = 8, Optional gras As Boolean = False, Optional couleur As Long = 0, Optional aligne As Long = 1)
    Dim s As Shape, h As Double
    h = taille * 1.6
    Set s = ws.Shapes.AddTextbox(msoTextOrientationHorizontal, x, y - h / 2, w, h)
    s.Name = "Schema_" & nom
    s.Fill.Visible = msoFalse
    s.Line.Visible = msoFalse
    With s.TextFrame2
        .MarginLeft = 1: .MarginRight = 1: .MarginTop = 0: .MarginBottom = 0
        .WordWrap = msoFalse
        .AutoSize = msoAutoSizeNone
        .VerticalAnchor = msoAnchorMiddle
        .TextRange.Text = texte
        .TextRange.Font.Size = taille
        .TextRange.Font.Bold = IIf(gras, msoTrue, msoFalse)
        .TextRange.Font.Fill.ForeColor.RGB = couleur
        .TextRange.ParagraphFormat.Alignment = aligne
    End With
    s.Placement = xlMove
End Sub
Private Sub SchCote(ws As Worksheet, nom As String, x1 As Double, y1 As Double, x2 As Double, y2 As Double, texte As String, Optional couleur As Long = 0)
    Dim s As Shape
    Set s = SchLigne(ws, nom, x1, y1, x2, y2, couleur, 0.75)
    s.Line.BeginArrowheadStyle = msoArrowheadTriangle
    s.Line.EndArrowheadStyle = msoArrowheadTriangle
    s.Line.BeginArrowheadLength = msoArrowheadShort
    s.Line.EndArrowheadLength = msoArrowheadShort
    If Abs(y2 - y1) < 0.5 Then
        SchTexte ws, nom & "T", (x1 + x2) / 2 - 70, y1 - 7, 140, texte, 7, False, couleur, 2
    Else
        SchTexte ws, nom & "T", x1 + 3, (y1 + y2) / 2, 90, texte, 7, False, couleur, 1
    End If
End Sub
Private Function SchHaut(ws As Worksheet, r1 As Long, r2 As Long) As Double
    SchHaut = ws.Rows(r2 + 1).Top - ws.Rows(r1).Top
End Function
Public Function CouleurCouche(i As Long) As Long
    CouleurCouche = Choose((i Mod 15) + 1, RGB(250, 225, 120), RGB(190, 150, 110), RGB(170, 200, 165), RGB(165, 185, 220), RGB(235, 175, 90), RGB(214, 186, 140), RGB(200, 170, 210), RGB(150, 200, 200), RGB(240, 160, 150), RGB(165, 170, 190), RGB(220, 235, 150), RGB(150, 120, 100), RGB(240, 200, 220), RGB(180, 210, 120), RGB(210, 210, 175))
End Function
Private Sub SchemaProfil(ws As Worksheet)
    Dim x0 As Double, y0 As Double, w As Double, h As Double, xg As Double, wg As Double
    Dim yG As Double, ech As Double, nb As Long, i As Long, z As Double, ep As Double
    Dim zTot As Double, zMax As Double, zA As Double, zP As Double, reco As Double, zE As Double
    Dim xc As Double, ang As Double, dx As Double, nom As String, neutre As Boolean
    Dim tn As Double, ar As Double, phi As Double, xAxe As Double, yZ As Double, xCote As Double
    Dim sc As Shape
    x0 = ws.Columns("H").Left + 10
    y0 = ws.Rows(LIGNE_PIEU - 1).Top
    w = 380
    h = Application.WorksheetFunction.Max(SchHaut(ws, LIGNE_PIEU - 1, LIGNE_PIEU + 25), 300)
    SchRect ws, "ProfilCadre", x0, y0, w, h, RGB(255, 255, 255), COUL_TITRE
    SchTexte ws, "ProfilTitre", x0, y0 + 12, w, "PROFIL EN LONG DU MICROPIEU", 10, True, COUL_TITRE, 2
    nb = CLng(SchNum(ws.Range(CELLULE_NB_COUCHES).Value))
    If nb < 1 Then nb = 1
    If nb > MAX_COUCHES Then nb = MAX_COUCHES
    For i = 0 To nb - 1
        zTot = zTot + SchNum(ws.Range("G" & LIGNE_COUCHES + i).Value)
        If CStr(ws.Range("P" & LIGNE_COUCHES + i).Value) = "Oui" Then zA = zTot
    Next i
    reco = Abs(SchNum(ws.Range("D" & LIGNE_DONNEES_FONDATION + 2).Value))
    tn = SchNum(ws.Range("D" & LIGNE_TN).Value)
    ar = SchNum(ws.Range("D" & LIGNE_DONNEES_FONDATION + 1).Value)
    zE = 0
    If Not IsEmpty(ws.Range("D" & LIGNE_TN).Value) And Not IsEmpty(ws.Range("D" & LIGNE_DONNEES_FONDATION + 1).Value) Then
        zE = tn - ar
        If zE < 0 Then zE = 0
    End If
    zP = zA
    If zP <= zE Then zP = zE + 0.75 * Application.WorksheetFunction.Max(zTot - zE, 1)
    zMax = Application.WorksheetFunction.Max(zTot, reco, zP, 1)
    xAxe = x0 + 62
    xg = xAxe + 6: wg = w - (xg - x0) - 10
    yG = y0 + 50
    ech = (h - 50 - 24) / zMax
    SchLigne ws, "Axe", xAxe, yG, xAxe, yG + zMax * ech, 0, 0.75
    SchTexte ws, "AxeTitre", x0 + 2, yG - 16, 120, "Profondeur / TN (m)", 7, True, 0, 1
    z = 0
    For i = 0 To nb - 1
        ep = SchNum(ws.Range("G" & LIGNE_COUCHES + i).Value)
        If ep > 0 Then
            neutre = (CStr(ws.Range("O" & LIGNE_COUCHES + i).Value) = "Oui")
            Set sc = SchRect(ws, "Couche" & i + 1, xg, yG + z * ech, wg, ep * ech, CouleurCouche(i), RGB(120, 110, 100))
            If neutre Then
                sc.Fill.Patterned msoPatternWideUpwardDiagonal
                sc.Fill.ForeColor.RGB = RGB(130, 130, 130)
                sc.Fill.BackColor.RGB = CouleurCouche(i)
            End If
            nom = CStr(ws.Range("C" & LIGNE_COUCHES + i).Value)
            If nom = "" Then nom = "Couche " & i + 1
            If neutre Then nom = nom & " (neutralisée)"
            If ep * ech >= 10 Then SchTexte ws, "CoucheNom" & i + 1, xg + wg * 0.55, yG + (z + ep / 2) * ech, wg * 0.45 - 4, nom, 7, True, RGB(40, 30, 20), 1
            z = z + ep
            yZ = yG + z * ech
            SchLigne ws, "Grad" & i + 1, xAxe - 4, yZ, xAxe, yZ, 0, 0.75
            SchTexte ws, "CoucheZ" & i + 1, x0 + 2, yZ, xAxe - x0 - 7, Format(z, "0.00"), 7, False, 0, 3
        End If
    Next i
    SchLigne ws, "TN", xAxe - 4, yG, xg + wg, yG, RGB(90, 70, 40), 2
    SchTexte ws, "TNtexte", x0 + 2, yG, xAxe - x0 - 7, "TN 0.00", 7, True, 0, 3
    If CStr(ws.Range("D" & LIGNE_DONNEES_FONDATION + 3).Value) = "Oui" Then
        z = SchNum(ws.Range("D" & LIGNE_DONNEES_FONDATION + 5).Value)
        If tn <> 0 And Abs(z) > zMax Then z = tn - z
        z = Abs(z)
        If z <= zMax Then
            yZ = yG + z * ech
            SchLigne ws, "Nappe", xg, yZ, xg + wg, yZ, RGB(0, 112, 192), 1.25, True
            SchTexte ws, "NappeTexte", xg + wg - 122, yZ - 7, 120, ChrW(9661) & " Nappe " & Format(z, "0.00") & " m", 7, True, RGB(0, 112, 192), 3
        End If
    End If
    If reco > 0 Then
        yZ = yG + reco * ech
        SchLigne ws, "Reco", xAxe - 4, yZ, xg + wg, yZ, RGB(192, 0, 0), 1, True
        SchTexte ws, "RecoTexte", xg + wg - 202, yZ - 7, 200, "Base du micropieu " & Format(reco, "0.00") & " m", 7, False, RGB(192, 0, 0), 3
    End If
    xc = xg + wg * 0.28
    SchRect ws, "Semelle", xc - 30, yG + zE * ech - 12, 60, 12, RGB(166, 166, 166), RGB(64, 64, 64)
    SchTexte ws, "SemelleTexte", xc + 32, yG + zE * ech - 6, 110, "Fondation existante", 7, False, 0, 1
    ang = 0
    If CStr(ws.Range("D" & LIGNE_PIEU + 2).Value) = "Oui" Then ang = SchNum(ws.Range("D" & LIGNE_PIEU + 3).Value)
    dx = Tan(ang * Application.WorksheetFunction.Pi() / 180) * (zP - zE) * ech
    SchLigne ws, "Pieu", xc, yG + zE * ech, xc + dx, yG + zP * ech, COUL_TITRE, 4
    phi = SchNum(ws.Range("D" & LIGNE_DIAMETRES).Value)
    SchTexte ws, "PieuTexte", xc - 20 + dx, yG + zP * ech + 9, 170, "Micropieu" & IIf(phi > 0, " " & ChrW(934) & " " & Format(phi, "0.000") & " m", "") & IIf(ang <> 0, " - " & ChrW(945) & " = " & Format(ang, "0.0") & "°", ""), 7, True, COUL_TITRE, 1
    xCote = xc + Application.WorksheetFunction.Max(dx, 0) + 40
    If zE > 0 Then SchCote ws, "CoteArase", xCote, yG, xCote, yG + zE * ech, "e = " & Format(zE, "0.00") & " m"
    SchCote ws, "CoteLongueur", xCote, yG + zE * ech, xCote, yG + zP * ech, "L = " & Format(zP - zE, "0.00") & " m", COUL_TITRE
    SchLigne ws, "RappelPointe", xc + dx, yG + zP * ech, xCote + 4, yG + zP * ech, COUL_TITRE, 0.5, True
    SchLigne ws, "RappelArase", xc + 30, yG + zE * ech, xCote + 4, yG + zE * ech, 0, 0.5, True
End Sub
Private Sub SchemaPlan(ws As Worksheet)
    Dim x0 As Double, y0 As Double, w As Double, h As Double, xc As Double, yc As Double
    Dim b0 As Double, dExt As Double, dInt As Double, tube As Boolean, df As Double, de As Double, di As Double
    Dim yH As Double, yB As Double
    x0 = ws.Columns("F").Left + 10
    y0 = ws.Rows(LIGNE_ACIER - 1).Top
    w = 340
    h = Application.WorksheetFunction.Max(SchHaut(ws, LIGNE_ACIER - 1, LIGNE_ACIER + 14), 240)
    SchRect ws, "PlanCadre", x0, y0, w, h, RGB(255, 255, 255), COUL_TITRE
    SchTexte ws, "PlanTitre", x0, y0 + 12, w, "VUE EN PLAN DU MICROPIEU", 10, True, COUL_TITRE, 2
    b0 = SchNum(ws.Range("D" & LIGNE_DIAMETRES).Value) * 1000
    dExt = SchNum(ws.Range("D" & LIGNE_ACIER + 2).Value)
    dInt = SchNum(ws.Range("D" & LIGNE_ACIER + 4).Value)
    tube = (InStr(1, CStr(ws.Range("D" & LIGNE_ACIER).Value), "Tube", vbTextCompare) > 0)
    If b0 <= 0 Then b0 = Application.WorksheetFunction.Max(dExt * 1.5, 150)
    df = Application.WorksheetFunction.Min(170, h - 110)
    If df < 60 Then df = 60
    de = df * dExt / b0
    di = IIf(tube And dInt > 0, df * dInt / b0, 0)
    xc = x0 + 20 + df / 2: yc = y0 + 30 + 40 + df / 2
    SchRect ws, "Forage", xc - df / 2, yc - df / 2, df, df, RGB(200, 200, 200), RGB(110, 110, 110), True
    If de > 0 Then SchRect ws, "Armature", xc - de / 2, yc - de / 2, de, de, RGB(70, 70, 70), RGB(30, 30, 30), True
    If di > 0 Then SchRect ws, "Interieur", xc - di / 2, yc - di / 2, di, di, RGB(255, 255, 255), RGB(30, 30, 30), True
    yB = yc + df / 2 + 14
    SchLigne ws, "RappelF1", xc - df / 2, yc, xc - df / 2, yB + 3, RGB(110, 110, 110), 0.5
    SchLigne ws, "RappelF2", xc + df / 2, yc, xc + df / 2, yB + 3, RGB(110, 110, 110), 0.5
    SchCote ws, "CoteForage", xc - df / 2, yB, xc + df / 2, yB, "B0 = " & Format(b0, "0") & " mm"
    If de > 0 Then
        yH = yc - df / 2 - 12
        SchLigne ws, "RappelE1", xc - de / 2, yc, xc - de / 2, yH - 3, RGB(30, 30, 30), 0.5
        SchLigne ws, "RappelE2", xc + de / 2, yc, xc + de / 2, yH - 3, RGB(30, 30, 30), 0.5
        SchCote ws, "CoteExt", xc - de / 2, yH, xc + de / 2, yH, IIf(tube, "d ext = ", "d = ") & Format(dExt, "0.0") & " mm"
    End If
    If di > 0 Then
        SchCote ws, "CoteInt", xc - di / 2, yc, xc + di / 2, yc, "d int = " & Format(dInt, "0.0") & " mm"
    End If
    SchTexte ws, "Legende1", xc + df / 2 + 15, yc - 36, 130, IIf(tube, "Armature : tube", "Armature : barre"), 8, True, RGB(70, 70, 70), 1
    SchTexte ws, "Legende2", xc + df / 2 + 15, yc - 20, 130, IIf(tube, "d ext = ", "d = ") & Format(dExt, "0.0") & " mm", 8, False, 0, 1
    If tube Then SchTexte ws, "Legende3", xc + df / 2 + 15, yc - 6, 130, "d int = " & Format(dInt, "0.0") & " mm", 8, False, 0, 1
    If tube Then SchTexte ws, "Legende4", xc + df / 2 + 15, yc + 8, 130, "e = " & Format(SchNum(ws.Range("D" & LIGNE_ACIER + 3).Value), "0.0") & " mm", 8, False, 0, 1
    SchTexte ws, "Legende5", xc + df / 2 + 15, yc + 26, 130, "Coulis : forage B0", 8, False, RGB(110, 110, 110), 1
End Sub
Public Sub FormatsCotes(ws As Worksheet)
    Dim u As String, r As Variant, lm As Long
    On Error Resume Next
    lm = LIGNE_DONNEES_FONDATION
    u = Replace(Trim(CStr(ws.Range("E" & LIGNE_TN).Value)), """", "")
    If u = "" Then u = "m"
    For Each r In Array(LIGNE_TN, lm + 1, lm + 2)
        ws.Range("D" & r).NumberFormat = "0.00"" " & u & """"
    Next r
    ws.Range("E" & lm + 1 & ":E" & lm + 2).ClearContents
    ws.Range("E" & LIGNE_TN).Font.Color = RGB(255, 255, 255)
    For Each r In Array(LIGNE_TN - 1, LIGNE_TN, lm + 1, lm + 2, lm + 3, lm + 4, lm + 5)
        ws.Range("E" & r).Interior.Pattern = xlNone
        ws.Range("B" & r & ":E" & r).Borders.LineStyle = xlContinuous
    Next r
    On Error GoTo 0
End Sub
Private Sub BorduresColonneE(ws As Worksheet)
    Dim r As Long, e As Range, vide As Boolean
    On Error Resume Next
    For r = 5 To LIGNE_ACIER + 21
        Set e = ws.Range("E" & r)
        If r >= LIGNE_COUCHES - 1 And r <= LIGNE_COUCHES + MAX_COUCHES - 1 Then
        ElseIf Not e.MergeCells And e.Borders(xlEdgeLeft).LineStyle <> xlNone Then
            vide = (Trim(CStr(e.Text)) = "") Or (e.Font.Color = RGB(255, 255, 255) And e.Interior.Pattern = xlNone)
            If vide And e.Interior.Pattern = xlNone Then
                e.Borders(xlEdgeTop).LineStyle = xlNone
                e.Borders(xlEdgeBottom).LineStyle = xlNone
                e.Borders(xlEdgeRight).LineStyle = xlNone
                ws.Range("D" & r).Borders(xlEdgeRight).LineStyle = xlContinuous
            End If
        End If
    Next r
    On Error GoTo 0
End Sub
Private Sub EtendreEntete(ws As Worksheet)
    Dim x As Double, cf As Long, r As Long, coul As Long, rv As Variant
    On Error Resume Next
    x = ws.Columns("F").Left + 10 + 340
    cf = 16
    Do While ws.Cells(1, cf + 1).Left < x And cf < 60
        cf = cf + 1
    Loop
    For Each rv In Array(3, 7)
        r = CLng(rv)
        coul = ws.Range("B" & r).Interior.Color
        ws.Range("B" & r).MergeArea.UnMerge
        With ws.Range(ws.Cells(r, 2), ws.Cells(r, cf))
            .Merge
            .Interior.Color = coul
            .HorizontalAlignment = xlCenter
            .VerticalAlignment = xlCenter
        End With
    Next rv
    For r = 8 To LIGNE_ACIER + 25
        coul = ws.Range("B" & r).Interior.Color
        If ws.Range("B" & r).Interior.Pattern <> xlNone And (coul = 5898259 Or coul = 8139520) Then
            ws.Range(ws.Cells(r, 2), ws.Cells(r, cf)).Interior.Color = coul
        End If
    Next r
    On Error GoTo 0
End Sub
Private Sub SchemaPlatine(ws As Worksheet)
    Dim x0 As Double, y0 As Double, w As Double, h As Double, nom As String, k As Long
    Dim a As Double, t As Double, d As Double, c As Double, ech As Double
    Dim pa As Double, pt As Double, pd As Double, xc As Double, yP As Double, yBas As Double
    x0 = ws.Columns("F").Left + 10
    y0 = ws.Rows(LIGNE_ACIER + 15).Top + 4
    w = 340
    h = Application.WorksheetFunction.Max(SchHaut(ws, LIGNE_ACIER + 15, LIGNE_ACIER + 21) - 8, 190)
    SchRect ws, "PlatineCadre", x0, y0, w, h, RGB(255, 255, 255), COUL_TITRE
    SchTexte ws, "PlatineTitre", x0, y0 + 12, w, "VUE LONGITUDINALE DE LA PLATINE D'APPUI", 10, True, COUL_TITRE, 2
    nom = CStr(ws.Range("D" & LIGNE_ACIER + 15).Value)
    k = InStr(1, nom, "carrée", vbTextCompare)
    If k > 0 Then a = Val(Mid(nom, k + 6))
    t = SchNum(ws.Range("D" & LIGNE_ACIER + 16).Value)
    d = SchNum(ws.Range("D" & LIGNE_ACIER + 2).Value)
    If a <= 0 Then a = 200
    If t <= 0 Then t = 20
    c = (a - d) / 2
    ech = 180 / a
    pa = a * ech
    pt = Application.WorksheetFunction.Max(6, Application.WorksheetFunction.Min(t * ech, 22))
    pd = Application.WorksheetFunction.Max(d * ech, 4)
    xc = x0 + 30 + pa / 2
    yP = y0 + 62
    yBas = y0 + h - 40
    With SchRect(ws, "Platine", xc - pa / 2, yP, pa, pt, RGB(150, 150, 150), RGB(40, 40, 40))
        .Fill.Patterned msoPatternWideUpwardDiagonal
        .Fill.ForeColor.RGB = RGB(60, 60, 60)
        .Fill.BackColor.RGB = RGB(200, 200, 200)
    End With
    SchRect ws, "PlatineTube", xc - pd / 2, yP + pt, pd, yBas - (yP + pt), RGB(120, 120, 120), RGB(40, 40, 40)
    SchLigne ws, "PlatRappelA1", xc - pa / 2, yP - 2, xc - pa / 2, yP - 20, RGB(110, 110, 110), 0.5
    SchLigne ws, "PlatRappelA2", xc + pa / 2, yP - 2, xc + pa / 2, yP - 20, RGB(110, 110, 110), 0.5
    SchCote ws, "PlatCoteA", xc - pa / 2, yP - 16, xc + pa / 2, yP - 16, "a = " & Format(a, "0") & " mm"
    SchLigne ws, "PlatRappelE1", xc - pa / 2 - 2, yP, xc - pa / 2 - 18, yP, RGB(110, 110, 110), 0.5
    SchLigne ws, "PlatRappelE2", xc - pa / 2 - 2, yP + pt, xc - pa / 2 - 18, yP + pt, RGB(110, 110, 110), 0.5
    SchCote ws, "PlatCoteE", xc - pa / 2 - 12, yP, xc - pa / 2 - 12, yP + pt, ""
    SchTexte ws, "PlatCoteET", x0 + 2, yP + pt / 2, xc - pa / 2 - 16 - x0, "e = " & Format(t, "0") & " mm", 7, False, 0, 3
    If c > 0 Then
        SchLigne ws, "PlatRappelC", xc - pa / 2, yP + pt, xc - pa / 2, yP + pt + 22, RGB(110, 110, 110), 0.5
        SchCote ws, "PlatCoteC", xc - pa / 2, yP + pt + 16, xc - pd / 2, yP + pt + 16, ""
        SchTexte ws, "PlatCoteCT", xc - pa / 2, yP + pt + 26, (pa - pd) / 2, "c = " & Format(c, "0") & " mm", 7, False, 0, 2
    End If
    SchCote ws, "PlatCoteD", xc - pd / 2, yBas - 12, xc + pd / 2, yBas - 12, ""
    SchTexte ws, "PlatCoteDT", xc + pd / 2 + 4, yBas - 12, 120, "micropieu d = " & Format(d, "0.0") & " mm", 7, False, 0, 1
    SchTexte ws, "PlatLeg1", xc + pa / 2 + 12, yP - 4, x0 + w - (xc + pa / 2 + 14), "Platine carrée", 8, True, RGB(70, 70, 70), 1
    SchTexte ws, "PlatLeg2", xc + pa / 2 + 12, yP + 10, x0 + w - (xc + pa / 2 + 14), Format(a, "0") & " x " & Format(a, "0") & " mm", 8, False, 0, 1
    SchTexte ws, "PlatLeg3", xc + pa / 2 + 12, yP + 24, x0 + w - (xc + pa / 2 + 14), "e = " & Format(t, "0") & " mm", 8, False, 0, 1
    SchTexte ws, "PlatLeg4", xc + pa / 2 + 12, yP + 38, x0 + w - (xc + pa / 2 + 14), CStr(ws.Range("D" & LIGNE_ACIER + 17).Value), 8, False, 0, 1
    SchTexte ws, "PlatLeg5", xc + pa / 2 + 12, yP + 52, x0 + w - (xc + pa / 2 + 14), "c = (a - d) / 2", 8, False, RGB(110, 110, 110), 1
End Sub
