Attribute VB_Name = "NoteDeCalcul"
Option Explicit
' Couleurs de la charte graphique GEOSKILLS (Bleu Nuit, Bleu Foncé, Bleu Océan, Vert Émeraude ; module Charte)
Private Const COUL_TITRE As Long = 5898259         ' RGB(19, 0, 90) : Bleu Nuit (charte GEOSKILLS)
Private Const COUL_ENTETE As Long = 11371036       ' RGB(28, 130, 173) : Bleu Océan (en-têtes, texte blanc)
Private Const COUL_CALCUL As Long = 16777215       ' RGB(255, 255, 255) : Blanc (valeurs calculées)
Private Const COUL_SOUS_TITRE As Long = 8964355    ' RGB(3, 201, 136) : Vert Émeraude (titres de tableaux, remplis en Bleu Foncé par AppliquerCharte)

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
    Dim wsNote As Worksheet, wsCalc As Worksheet, wsVerif As Worksheet, res As Variant, etape As String
    Dim lig As Long, ligEnt As Long, nbMP As Long, iMic As Long, kk As Long, col As Long, ligCalc As Long
    Dim colComb As Long, colDiam As Long, colRet As Long, colReel As Long, colAlt As Long, colVerif As Long, colIncl As Long, colAng As Long
    Dim ligPlat As Long, ligTitreP As Long, ligAcier As Long, ligPieu As Long, ligTab As Long, txt As String

    On Error GoTo Erreur
    etape = "feuilles du projet"
    Application.ScreenUpdating = False
    Set wsCalc = ActiveWorkbook.Worksheets("Calcul Portance")
    On Error Resume Next
    Set wsVerif = ActiveWorkbook.Worksheets("Vérification structurelle")
    Set wsNote = ActiveWorkbook.Worksheets(NOM_FEUILLE)
    On Error GoTo Erreur
    If wsNote Is Nothing Then
        Set wsNote = ActiveWorkbook.Worksheets.Add(After:=ActiveWorkbook.Worksheets(ActiveWorkbook.Worksheets.Count))
        wsNote.Name = NOM_FEUILLE
    End If
    wsNote.Cells.Clear
    For kk = wsNote.Shapes.Count To 1 Step -1
        wsNote.Shapes(kk).Delete
    Next kk
    ligAcier = LIGNE_ACIER
    ligPieu = LIGNE_PIEU

    ' --- Micropieux de « Calcul Portance » (vérification de la profondeur) et colonnes
    ' repérées par leur en-tête ---
    etape = "micropieux de « Calcul Portance »"
    res = Application.Match("N° MICROPIEU", wsCalc.Range("A1:A5000"), 0)
    If IsError(res) Then
        MsgBox "Tableau des micropieux introuvable dans « Calcul Portance » : créez d'abord la " & _
            "descente de charges, sa matrice des micropieux et « Calcul Portance ».", vbExclamation
        GoTo Fin
    End If
    ligEnt = CLng(res)
    Do While Left(CStr(wsCalc.Range("A" & ligEnt + 3 + nbMP).Value), 2) = "MP"
        nbMP = nbMP + 1
        If nbMP > 500 Then Exit Do
    Loop
    For col = 1 To 80
        txt = CStr(wsCalc.Cells(ligEnt, col).Value)
        If txt = "COMBINAISONS DE CHARGES VERTICALES (kN)" Then colComb = col
        If txt = "DIAMÈTRE DU MICROPIEU (m)" And colDiam = 0 Then colDiam = col
        If txt = "PROFONDEUR RETENUE (m)" Then colRet = col
        If txt = "PROFONDEUR RÉELLE (m)" Then colReel = col
        If Left(txt, 9) = "ALTITUDES" Then colAlt = col
        If Left(txt, 26) = "VÉRIFICATION DE LA LONGUEU" Then colVerif = col + 3
        If txt = "INCLINAISON" Then           ' colonnes « Incliné » puis « Angle (°) »
            If colIncl = 0 Then
                colIncl = col
            ElseIf colAng = 0 Then
                colAng = col
            End If
        End If
    Next col

    ' --- Tableau des platines de « Vérification structurelle » (en-tête « N° micropieu »
    ' sous son titre) ---
    If Not wsVerif Is Nothing Then
        res = Application.Match(TITRE_PLATINE, wsVerif.Range("A1:A5000"), 0)
        If Not IsError(res) Then
            ligTitreP = CLng(res)
            For lig = ligTitreP + 1 To ligTitreP + 60
                If CStr(wsVerif.Range("A" & lig).Value) = "N° micropieu" Then ligPlat = lig: Exit For
            Next lig
        End If
    End If

    ' --- Titre ---
    etape = "titre"
    With wsNote.Range("B3:M3")
        .Merge
        .Value = "NOTE DE CALCUL - MICROPIEUX DE REPRISE EN SOUS-ŒUVRE"
        .Font.Bold = True
        .Font.Size = 14
        .Font.Color = RGB(255, 255, 255)
        .Interior.Color = COUL_TITRE
        .HorizontalAlignment = xlCenter
        .VerticalAlignment = xlCenter
    End With
    wsNote.Rows(3).RowHeight = 24
    wsNote.Rows("1:2").RowHeight = 30

    ' --- Projet ---
    etape = "projet"
    lig = 6
    SousTitre wsNote, lig, "Projet"
    lig = lig + 1
    For kk = 0 To 3
        Ligne wsNote, lig + kk, CStr(Array("Nom du projet", "Lieu", "Maître d'ouvrage", "Phase du projet")(kk)), _
            "=" & DONNEES & "$C$" & 8 + kk & "&""""", ""
    Next kk
    Ligne wsNote, lig + 4, "Date", "=" & DONNEES & "$H$4", ""
    wsNote.Range("D" & lig + 4).NumberFormat = "dd/mm/yyyy"
    Cadre wsNote, lig, lig + 4

    ' --- Micropieu ---
    etape = "micropieu"
    lig = lig + 7
    SousTitre wsNote, lig, "Micropieu"
    lig = lig + 1
    Ligne wsNote, lig, "Type de micropieu (NF P94-262, tableau A.1)", "=" & DONNEES & "$D$" & ligPieu, ""
    Ligne wsNote, lig + 1, "Abréviation / catégorie", "=" & DONNEES & "$D$" & ligPieu + 11 & "&"" - catégorie ""&" & _
        DONNEES & "$D$" & ligPieu + 10, ""
    Ligne wsNote, lig + 2, "Mode de fonctionnement", "=" & DONNEES & "$D$" & ligPieu + 12, ""
    Ligne wsNote, lig + 3, "Méthode de calcul de la portance", "=" & DONNEES & CELLULE_METHODE, ""
    Ligne wsNote, lig + 4, "Nombre de micropieux", "=" & nbMP, ""
    Cadre wsNote, lig, lig + 4

    ' --- Armature (tube) ---
    etape = "armature"
    lig = lig + 7
    SousTitre wsNote, lig, "Armature du micropieu"
    lig = lig + 1
    Ligne wsNote, lig, "Type d'armature", "=" & DONNEES & "$D$" & ligAcier, ""
    Ligne wsNote, lig + 1, "Désignation", "=" & DONNEES & "$D$" & ligAcier + 1, ""
    Ligne wsNote, lig + 2, "Diamètre extérieur", "=N(" & DONNEES & "$D$" & ligAcier + 2 & ")", "mm"
    Ligne wsNote, lig + 3, "Épaisseur e", "=N(" & DONNEES & "$D$" & ligAcier + 3 & ")", "mm"
    Ligne wsNote, lig + 4, "Diamètre intérieur", "=N(" & DONNEES & "$D$" & ligAcier + 4 & ")", "mm"
    Ligne wsNote, lig + 5, "Section d'acier As", "=N(" & DONNEES & "$D$" & ligAcier + 5 & ")", "mm²"
    Ligne wsNote, lig + 6, "Limite d'élasticité fyk", "=N(" & DONNEES & "$D$" & ligAcier + 7 & ")", "MPa"
    Ligne wsNote, lig + 7, "Rayon de corrosion (perte d'épaisseur)", "=N(" & DONNEES & "$D$" & ligAcier + 13 & ")", "mm"
    wsNote.Range("D" & lig + 2 & ":D" & lig + 4 & ",D" & lig + 7).NumberFormat = "0.0"
    wsNote.Range("D" & lig + 5 & ":D" & lig + 6).NumberFormat = "0"
    If Not wsVerif Is Nothing Then
        res = Application.Match("Section du tube", wsVerif.Range("B1:B5000"), 0)
        If Not IsError(res) Then
            Ligne wsNote, lig + 8, "Vérification de la section (NF EN 1993-1-1)", "=" & VERIF & "$D$" & CLng(res), ""
            Cadre wsNote, lig, lig + 8
            lig = lig + 1
        Else
            Cadre wsNote, lig, lig + 7
        End If
    Else
        Cadre wsNote, lig, lig + 7
    End If

    ' --- Platine ---
    etape = "platine"
    lig = lig + 10
    SousTitre wsNote, lig, "Platine d'appui"
    lig = lig + 1
    Ligne wsNote, lig, "Platine (catalogue)", "=" & DONNEES & "$D$" & ligAcier + 15, ""
    Ligne wsNote, lig + 1, "Épaisseur t", "=N(" & DONNEES & "$D$" & ligAcier + 16 & ")", "mm"
    Ligne wsNote, lig + 2, "Nuance de l'acier", "=" & DONNEES & "$D$" & ligAcier + 17, ""
    Ligne wsNote, lig + 3, "Limite d'élasticité fy", "=N(" & DONNEES & "$D$" & ligAcier + 18 & ")", "MPa"
    wsNote.Range("D" & lig + 1 & ",D" & lig + 3).NumberFormat = "0"
    Cadre wsNote, lig, lig + 3

    ' --- Tableau par micropieu ---
    etape = "tableau des micropieux"
    lig = lig + 6
    SousTitre wsNote, lig, "Micropieux : charges, diamètre, longueur, tube et platine"
    ligTab = lig + 1
    wsNote.Range("B" & ligTab & ":Q" & ligTab).Value = Array("N° micropieu", "Charge ELS CARA (kN)", _
        "Charge ELS QP (kN)", "Charge ELU FOND (kN)", "Charge ELU ACC (kN)", "Incliné / angle (°)", _
        "Diamètre retenu " & ChrW(934) & " (m)", "Profondeur retenue D (m)", "Profondeur réelle (m)", _
        "Ztête", "Zpointe", "Vérification de la longueur (3 " & ChrW(934) & ")", "Tube (désignation)", _
        "Platine retenue", "Vérification de la platine", "Armature : d x e (mm)")
    For iMic = 1 To nbMP
        lig = ligTab + iMic
        ligCalc = ligEnt + 2 + iMic                       ' ligne du micropieu dans « Calcul Portance »
        wsNote.Range("B" & lig).Formula = "=" & CALCUL & "$A$" & ligCalc
        ' charge verticale de calcul de chaque combinaison : plus grande de Vmax et Vmin
        For kk = 0 To 3
            If colComb > 0 Then wsNote.Cells(lig, 3 + kk).Formula = "=MAX(N(" & CALCUL & wsCalc.Cells(ligCalc, colComb + 2 * kk).Address & _
                "),N(" & CALCUL & wsCalc.Cells(ligCalc, colComb + 2 * kk + 1).Address & "))"
        Next kk
        If colIncl > 0 And colAng > 0 Then wsNote.Range("G" & lig).Formula = "=IF(" & CALCUL & wsCalc.Cells(ligCalc, colIncl).Address & "=""Oui"",""Oui - ""&" & _
            "TEXT(N(" & CALCUL & wsCalc.Cells(ligCalc, colAng).Address & "),""0.0""),""Non"")"
        If colDiam > 0 Then wsNote.Range("H" & lig).Formula = "=" & CALCUL & wsCalc.Cells(ligCalc, colDiam).Address
        If colRet > 0 Then wsNote.Range("I" & lig).Formula = "=" & CALCUL & wsCalc.Cells(ligCalc, colRet).Address
        If colReel > 0 Then wsNote.Range("J" & lig).Formula = "=" & CALCUL & wsCalc.Cells(ligCalc, colReel).Address
        If colAlt > 0 Then
            wsNote.Range("K" & lig).Formula = "=" & CALCUL & wsCalc.Cells(ligCalc, colAlt).Address
            wsNote.Range("L" & lig).Formula = "=" & CALCUL & wsCalc.Cells(ligCalc, colAlt + 1).Address
        End If
        If colVerif > 0 Then wsNote.Range("M" & lig).Formula = "=" & CALCUL & wsCalc.Cells(ligCalc, colVerif).Address
        wsNote.Range("N" & lig).Formula = "=" & DONNEES & "$D$" & ligAcier + 1
        If ligPlat > 0 Then
            wsNote.Range("O" & lig).Formula = "=" & VERIF & "$R$" & ligPlat + 2 + iMic
            wsNote.Range("P" & lig).Formula = "=" & VERIF & "$X$" & ligPlat + 2 + iMic
        Else
            wsNote.Range("O" & lig).Formula = "=" & DONNEES & "$D$" & ligAcier + 15
            wsNote.Range("P" & lig).Value = "-"
        End If
        wsNote.Range("Q" & lig).Formula = "=TEXT(N(" & DONNEES & "$D$" & ligAcier + 2 & "),""0.0"")&"" x ""&TEXT(N(" & _
            DONNEES & "$D$" & ligAcier + 3 & "),""0.0"")"
    Next iMic
    lig = ligTab + Application.Max(nbMP, 1)
    With wsNote.Range("B" & ligTab & ":Q" & lig)
        .Borders.LineStyle = xlContinuous
        .HorizontalAlignment = xlCenter
        .VerticalAlignment = xlCenter
        .WrapText = True
    End With
    With wsNote.Range("B" & ligTab & ":Q" & ligTab)
        .Font.Bold = True
        .Interior.Color = COUL_ENTETE
    End With
    If nbMP > 0 Then
        wsNote.Range("C" & ligTab + 1 & ":Q" & lig).Interior.Color = COUL_CALCUL
        wsNote.Range("B" & ligTab + 1 & ":B" & lig).Font.Bold = True
        wsNote.Range("C" & ligTab + 1 & ":F" & lig).NumberFormat = "0.0"
        wsNote.Range("H" & ligTab + 1 & ":H" & lig).NumberFormat = "0.000"
        wsNote.Range("I" & ligTab + 1 & ":L" & lig).NumberFormat = "0.00"
        With wsNote.Range("M" & ligTab + 1 & ":M" & lig & ",P" & ligTab + 1 & ":P" & lig).FormatConditions
            .Delete
            .Add(xlTextString, String:="Non", TextOperator:=xlBeginsWith).Font.Color = RGB(192, 0, 0)
        End With
    End If
    wsNote.Rows(ligTab).RowHeight = 45
    wsNote.Range("B" & lig + 2).Value = "Charges : charges verticales de calcul en tête (plus grande de Vmax et Vmin), " & _
        "« Calcul Portance » ; profondeur réelle arrondie aux 10 cm supérieurs ; platine : « Vérification structurelle »."
    wsNote.Range("B" & lig + 2).Font.Italic = True
    wsNote.Range("B" & lig + 2).Font.Size = 9

    ' --- Mise en forme et impression ---
    etape = "mise en forme"
    wsNote.Columns("A").ColumnWidth = 3
    wsNote.Columns("B").ColumnWidth = 34
    wsNote.Columns("C").ColumnWidth = 14
    wsNote.Columns("D").ColumnWidth = 30
    wsNote.Columns("E:Q").ColumnWidth = 14
    On Error Resume Next                     ' charte graphique : titres remplis, couleurs, police 10
    Application.Run "AppliquerCharte", wsNote, 17
    On Error GoTo Erreur
    On Error Resume Next
    Application.Run "InsererLogo", wsNote          ' logo GEOSKILLS en haut à gauche (module DonneesProjet)
    With wsNote.PageSetup
        .Orientation = xlLandscape
        .Zoom = False
        .FitToPagesWide = 1
        .FitToPagesTall = False
        .CenterFooter = "Note de calcul - micropieux - page &P / &N"
    End With
    On Error GoTo Erreur
    wsNote.Activate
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
