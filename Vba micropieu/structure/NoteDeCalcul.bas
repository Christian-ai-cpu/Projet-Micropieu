Attribute VB_Name = "NoteDeCalcul"
Option Explicit
' Couleurs de la charte graphique GEOSKILLS (bleu nuit, bleu océan, vert émeraude)
Private Const COUL_TITRE As Long = 5898259         ' RGB(19, 0, 90) : Bleu Nuit (charte GEOSKILLS)
Private Const COUL_ENTETE As Long = 14337945       ' RGB(153, 199, 218) : Bleu Océan moyen (en-têtes)
Private Const COUL_CALCUL As Long = 15590349       ' RGB(205, 227, 237) : Bleu Océan clair (valeurs reprises)
Private Const COUL_SOUS_TITRE As Long = 6919680    ' RGB(0, 150, 105) : vert émeraude (titres secondaires)

' Module « Note de calcul » : feuille de synthèse des micropieux, à joindre à la note de
' calcul. Toutes les valeurs sont des formules liées aux feuilles « Données du projet »,
' « Calcul Portance » et « Vérification structurelle » (elles suivent leurs modifications) :
'   - projet : nom, lieu, maître d'ouvrage, phase, date ;
'   - micropieu : type (NF P94-262, tableau A.1), abréviation, catégorie, mode de
'     fonctionnement, méthode de calcul ;
'   - armature (tube) : type, désignation, diamètres extérieur et intérieur, épaisseur,
'     section, limite d'élasticité, rayon de corrosion ;
'   - platine : désignation, épaisseur, nuance, limite d'élasticité ;
'   - tableau par micropieu : charges verticales de calcul appliquées (ELS CARA, ELS QP,
'     ELU FOND, ELU ACC : plus grande de Vmax et Vmin), diamètre retenu, profondeur
'     retenue D, profondeur réelle, altitudes de la tête et de la pointe, vérification de
'     la longueur, tube, platine retenue et sa vérification (« Vérification structurelle »).
' La disposition (nombre de micropieux, lignes des autres feuilles) est relevée à la
' création : relancer CreerNoteDeCalcul après avoir recréé les autres feuilles.

Private Const NOM_FEUILLE As String = "Note de calcul"
Private Const DONNEES As String = "'Données du projet'!"
Private Const CALCUL As String = "'Calcul Portance'!"
Private Const VERIF As String = "'Vérification structurelle'!"

Public Sub CreerNoteDeCalcul()
    Dim ws As Worksheet, wc As Worksheet, wv As Worksheet, v As Variant, etape As String
    Dim r As Long, r0 As Long, m As Long, i As Long, k As Long, c As Long, lgC As Long
    Dim cC As Long, cD As Long, cR As Long, cRe As Long, cZ As Long, cF As Long, cI As Long, cA As Long
    Dim hP As Long, rT As Long, a As Long, lp As Long, rTab As Long, t As String

    On Error GoTo Erreur
    etape = "feuilles du projet"
    Application.ScreenUpdating = False
    Set wc = ActiveWorkbook.Worksheets("Calcul Portance")
    On Error Resume Next
    Set wv = ActiveWorkbook.Worksheets("Vérification structurelle")
    Set ws = ActiveWorkbook.Worksheets(NOM_FEUILLE)
    On Error GoTo Erreur
    If ws Is Nothing Then
        Set ws = ActiveWorkbook.Worksheets.Add(After:=ActiveWorkbook.Worksheets(ActiveWorkbook.Worksheets.Count))
        ws.Name = NOM_FEUILLE
    End If
    ws.Cells.Clear
    For k = ws.Shapes.Count To 1 Step -1
        ws.Shapes(k).Delete
    Next k
    a = LIGNE_ACIER
    lp = LIGNE_PIEU

    ' --- Micropieux de « Calcul Portance » (vérification de la profondeur) et colonnes
    ' repérées par leur en-tête ---
    etape = "micropieux de « Calcul Portance »"
    v = Application.Match("N° MICROPIEU", wc.Range("A1:A5000"), 0)
    If IsError(v) Then
        MsgBox "Tableau des micropieux introuvable dans « Calcul Portance » : créez d'abord la " & _
            "descente de charges, sa matrice des micropieux et « Calcul Portance ».", vbExclamation
        GoTo Fin
    End If
    r0 = CLng(v)
    Do While Left(CStr(wc.Range("A" & r0 + 3 + m).Value), 2) = "MP"
        m = m + 1
        If m > 500 Then Exit Do
    Loop
    For c = 1 To 80
        t = CStr(wc.Cells(r0, c).Value)
        If t = "COMBINAISONS DE CHARGES VERTICALES (kN)" Then cC = c
        If t = "DIAMÈTRE DU MICROPIEU (m)" And cD = 0 Then cD = c
        If t = "PROFONDEUR RETENUE (m)" Then cR = c
        If t = "PROFONDEUR RÉELLE (m)" Then cRe = c
        If Left(t, 9) = "ALTITUDES" Then cZ = c
        If Left(t, 26) = "VÉRIFICATION DE LA LONGUEU" Then cF = c + 3
        If t = "INCLINAISON" Then           ' colonnes « Incliné » puis « Angle (°) »
            If cI = 0 Then cI = c Else If cA = 0 Then cA = c
        End If
    Next c

    ' --- Tableau des platines de « Vérification structurelle » (en-tête « N° micropieu »
    ' sous son titre) ---
    If Not wv Is Nothing Then
        v = Application.Match(TITRE_PLATINE, wv.Range("A1:A5000"), 0)
        If Not IsError(v) Then
            rT = CLng(v)
            For r = rT + 1 To rT + 60
                If CStr(wv.Range("A" & r).Value) = "N° micropieu" Then hP = r: Exit For
            Next r
        End If
    End If

    ' --- Titre ---
    etape = "titre"
    With ws.Range("B3:M3")
        .Merge
        .Value = "NOTE DE CALCUL - MICROPIEUX DE REPRISE EN SOUS-ŒUVRE"
        .Font.Bold = True
        .Font.Size = 14
        .Font.Color = RGB(255, 255, 255)
        .Interior.Color = COUL_TITRE
        .HorizontalAlignment = xlCenter
        .VerticalAlignment = xlCenter
    End With
    ws.Rows(3).RowHeight = 24
    ws.Rows("1:2").RowHeight = 30

    ' --- Projet ---
    etape = "projet"
    r = 6
    SousTitre ws, r, "Projet"
    r = r + 1
    For k = 0 To 3
        Ligne ws, r + k, CStr(Array("Nom du projet", "Lieu", "Maître d'ouvrage", "Phase du projet")(k)), _
            "=" & DONNEES & "$C$" & 8 + k & "&""""", ""
    Next k
    Ligne ws, r + 4, "Date", "=" & DONNEES & "$H$4", ""
    ws.Range("D" & r + 4).NumberFormat = "dd/mm/yyyy"
    Cadre ws, r, r + 4

    ' --- Micropieu ---
    etape = "micropieu"
    r = r + 7
    SousTitre ws, r, "Micropieu"
    r = r + 1
    Ligne ws, r, "Type de micropieu (NF P94-262, tableau A.1)", "=" & DONNEES & "$D$" & lp, ""
    Ligne ws, r + 1, "Abréviation / catégorie", "=" & DONNEES & "$D$" & lp + 11 & "&"" - catégorie ""&" & _
        DONNEES & "$D$" & lp + 10, ""
    Ligne ws, r + 2, "Mode de fonctionnement", "=" & DONNEES & "$D$" & lp + 12, ""
    Ligne ws, r + 3, "Méthode de calcul de la portance", "=" & DONNEES & CELLULE_METHODE, ""
    Ligne ws, r + 4, "Nombre de micropieux", "=" & m, ""
    Cadre ws, r, r + 4

    ' --- Armature (tube) ---
    etape = "armature"
    r = r + 7
    SousTitre ws, r, "Armature du micropieu"
    r = r + 1
    Ligne ws, r, "Type d'armature", "=" & DONNEES & "$D$" & a, ""
    Ligne ws, r + 1, "Désignation", "=" & DONNEES & "$D$" & a + 1, ""
    Ligne ws, r + 2, "Diamètre extérieur", "=N(" & DONNEES & "$D$" & a + 2 & ")", "mm"
    Ligne ws, r + 3, "Épaisseur e", "=N(" & DONNEES & "$D$" & a + 3 & ")", "mm"
    Ligne ws, r + 4, "Diamètre intérieur", "=N(" & DONNEES & "$D$" & a + 4 & ")", "mm"
    Ligne ws, r + 5, "Section d'acier As", "=N(" & DONNEES & "$D$" & a + 5 & ")", "mm²"
    Ligne ws, r + 6, "Limite d'élasticité fyk", "=N(" & DONNEES & "$D$" & a + 7 & ")", "MPa"
    Ligne ws, r + 7, "Rayon de corrosion (perte d'épaisseur)", "=N(" & DONNEES & "$D$" & a + 13 & ")", "mm"
    ws.Range("D" & r + 2 & ":D" & r + 4 & ",D" & r + 7).NumberFormat = "0.0"
    ws.Range("D" & r + 5 & ":D" & r + 6).NumberFormat = "0"
    If Not wv Is Nothing Then
        v = Application.Match("Section du tube", wv.Range("B1:B5000"), 0)
        If Not IsError(v) Then
            Ligne ws, r + 8, "Vérification de la section (NF EN 1993-1-1)", "=" & VERIF & "$D$" & CLng(v), ""
            Cadre ws, r, r + 8
            r = r + 1
        Else
            Cadre ws, r, r + 7
        End If
    Else
        Cadre ws, r, r + 7
    End If

    ' --- Platine ---
    etape = "platine"
    r = r + 10
    SousTitre ws, r, "Platine d'appui"
    r = r + 1
    Ligne ws, r, "Platine (catalogue)", "=" & DONNEES & "$D$" & a + 15, ""
    Ligne ws, r + 1, "Épaisseur t", "=N(" & DONNEES & "$D$" & a + 16 & ")", "mm"
    Ligne ws, r + 2, "Nuance de l'acier", "=" & DONNEES & "$D$" & a + 17, ""
    Ligne ws, r + 3, "Limite d'élasticité fy", "=N(" & DONNEES & "$D$" & a + 18 & ")", "MPa"
    ws.Range("D" & r + 1 & ",D" & r + 3).NumberFormat = "0"
    Cadre ws, r, r + 3

    ' --- Tableau par micropieu ---
    etape = "tableau des micropieux"
    r = r + 6
    SousTitre ws, r, "Micropieux : charges, diamètre, longueur, tube et platine"
    rTab = r + 1
    ws.Range("B" & rTab & ":Q" & rTab).Value = Array("N° micropieu", "Charge ELS CARA (kN)", _
        "Charge ELS QP (kN)", "Charge ELU FOND (kN)", "Charge ELU ACC (kN)", "Incliné / angle (°)", _
        "Diamètre retenu " & ChrW(934) & " (m)", "Profondeur retenue D (m)", "Profondeur réelle (m)", _
        "Ztête", "Zpointe", "Vérification de la longueur (3 " & ChrW(934) & ")", "Tube (désignation)", _
        "Platine retenue", "Vérification de la platine", "Armature : d x e (mm)")
    For i = 1 To m
        r = rTab + i
        lgC = r0 + 2 + i                       ' ligne du micropieu dans « Calcul Portance »
        ws.Range("B" & r).Formula = "=" & CALCUL & "$A$" & lgC
        ' charge verticale de calcul de chaque combinaison : plus grande de Vmax et Vmin
        For k = 0 To 3
            If cC > 0 Then ws.Cells(r, 3 + k).Formula = "=MAX(N(" & CALCUL & wc.Cells(lgC, cC + 2 * k).Address & _
                "),N(" & CALCUL & wc.Cells(lgC, cC + 2 * k + 1).Address & "))"
        Next k
        If cI > 0 And cA > 0 Then ws.Range("G" & r).Formula = "=IF(" & CALCUL & wc.Cells(lgC, cI).Address & "=""Oui"",""Oui - ""&" & _
            "TEXT(N(" & CALCUL & wc.Cells(lgC, cA).Address & "),""0.0""),""Non"")"
        If cD > 0 Then ws.Range("H" & r).Formula = "=" & CALCUL & wc.Cells(lgC, cD + 6).Address
        If cR > 0 Then ws.Range("I" & r).Formula = "=" & CALCUL & wc.Cells(lgC, cR).Address
        If cRe > 0 Then ws.Range("J" & r).Formula = "=" & CALCUL & wc.Cells(lgC, cRe).Address
        If cZ > 0 Then
            ws.Range("K" & r).Formula = "=" & CALCUL & wc.Cells(lgC, cZ).Address
            ws.Range("L" & r).Formula = "=" & CALCUL & wc.Cells(lgC, cZ + 1).Address
        End If
        If cF > 0 Then ws.Range("M" & r).Formula = "=" & CALCUL & wc.Cells(lgC, cF).Address
        ws.Range("N" & r).Formula = "=" & DONNEES & "$D$" & a + 1
        If hP > 0 Then
            ws.Range("O" & r).Formula = "=" & VERIF & "$R$" & hP + 2 + i
            ws.Range("P" & r).Formula = "=" & VERIF & "$X$" & hP + 2 + i
        Else
            ws.Range("O" & r).Formula = "=" & DONNEES & "$D$" & a + 15
            ws.Range("P" & r).Value = "-"
        End If
        ws.Range("Q" & r).Formula = "=TEXT(N(" & DONNEES & "$D$" & a + 2 & "),""0.0"")&"" x ""&TEXT(N(" & _
            DONNEES & "$D$" & a + 3 & "),""0.0"")"
    Next i
    r = rTab + Application.Max(m, 1)
    With ws.Range("B" & rTab & ":Q" & r)
        .Borders.LineStyle = xlContinuous
        .HorizontalAlignment = xlCenter
        .VerticalAlignment = xlCenter
        .WrapText = True
    End With
    With ws.Range("B" & rTab & ":Q" & rTab)
        .Font.Bold = True
        .Interior.Color = COUL_ENTETE
    End With
    If m > 0 Then
        ws.Range("C" & rTab + 1 & ":Q" & r).Interior.Color = COUL_CALCUL
        ws.Range("B" & rTab + 1 & ":B" & r).Font.Bold = True
        ws.Range("C" & rTab + 1 & ":F" & r).NumberFormat = "0.0"
        ws.Range("H" & rTab + 1 & ":H" & r).NumberFormat = "0.000"
        ws.Range("I" & rTab + 1 & ":L" & r).NumberFormat = "0.00"
        With ws.Range("M" & rTab + 1 & ":M" & r & ",P" & rTab + 1 & ":P" & r).FormatConditions
            .Delete
            .Add(xlTextString, String:="Non", TextOperator:=xlBeginsWith).Font.Color = RGB(192, 0, 0)
        End With
    End If
    ws.Rows(rTab).RowHeight = 45
    ws.Range("B" & r + 2).Value = "Charges : charges verticales de calcul en tête (plus grande de Vmax et Vmin), " & _
        "« Calcul Portance » ; profondeur réelle arrondie aux 10 cm supérieurs ; platine : « Vérification structurelle »."
    ws.Range("B" & r + 2).Font.Italic = True
    ws.Range("B" & r + 2).Font.Size = 9

    ' --- Mise en forme et impression ---
    etape = "mise en forme"
    ws.Columns("A").ColumnWidth = 3
    ws.Columns("B").ColumnWidth = 34
    ws.Columns("C").ColumnWidth = 14
    ws.Columns("D").ColumnWidth = 30
    ws.Columns("E:Q").ColumnWidth = 14
    ws.Cells.Font.Name = "CheGuevara Text Sans"   ' police principale de la charte graphique GEOSKILLS
    On Error Resume Next
    Application.Run "InsererLogo", ws          ' logo GEOSKILLS en haut à gauche (module DonneesProjet)
    With ws.PageSetup
        .Orientation = xlLandscape
        .Zoom = False
        .FitToPagesWide = 1
        .FitToPagesTall = False
        .CenterFooter = "Note de calcul - micropieux - page &P / &N"
    End With
    On Error GoTo Erreur
    ws.Activate
Fin:
    Application.ScreenUpdating = True
    Exit Sub
Erreur:
    MsgBox "Erreur pendant la création de la feuille « " & NOM_FEUILLE & " », partie « " & etape & _
        " » : " & Err.Description & " (n° " & Err.Number & ")", vbExclamation
    Resume Fin
End Sub

' Une ligne « intitulé (B:C fusionnées) | valeur ou formule (D) | unité (E) »
Private Sub Ligne(ws As Worksheet, r As Long, intitule As String, formule As String, unite As String)
    ws.Range("B" & r).Value = intitule
    ws.Range("B" & r & ":C" & r).Merge
    If Left(formule, 1) = "=" Then
        ws.Range("D" & r).Formula = formule
    Else
        ws.Range("D" & r).Value = formule
    End If
    ws.Range("E" & r).Value = unite
    ws.Range("D" & r).Interior.Color = COUL_CALCUL
    ws.Range("D" & r & ":E" & r).HorizontalAlignment = xlCenter
End Sub

' Bordures d'un bloc « intitulé | valeur | unité » (lignes r1 à r2)
Private Sub Cadre(ws As Worksheet, r1 As Long, r2 As Long)
    With ws.Range("B" & r1 & ":E" & r2)
        .Borders.LineStyle = xlContinuous
        .VerticalAlignment = xlCenter
        .WrapText = True
    End With
End Sub

' Titre secondaire en majuscules, vert émeraude
Private Sub SousTitre(ws As Worksheet, r As Long, texte As String)
    With ws.Range("B" & r)
        .Value = UCase(texte)
        .Font.Bold = True
        .Font.Underline = xlUnderlineStyleSingle
        .Font.Size = 12
        .Font.Color = COUL_SOUS_TITRE
    End With
End Sub
