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
Private mNoteEnCours As Boolean                 ' création de la note en cours
Private Const DONNEES As String = "'Données du projet'!"
Private Const CALCUL As String = "'Calcul Portance'!"
Private Const VERIF As String = "'Vérification structurelle'!"

' CreerNoteDeCalcul en calcul suspendu (un seul recalcul à la fin, module Charte)
Public Sub CreerNoteDeCalcul()
    Dim numErr As Long, descErr As String
    On Error Resume Next
    Application.Run "SuspendreCalcul"
    Err.Clear
    CreerNoteDeCalcul_Calcul
    numErr = Err.Number: descErr = Err.Description
    Application.Run "ReprendreCalcul"
    On Error GoTo 0
    If numErr <> 0 Then Err.Raise numErr, , descErr
End Sub

Private Sub CreerNoteDeCalcul_Calcul()
    Dim wsNote As Worksheet, wsCalc As Worksheet, wsVerif As Worksheet, res As Variant, etape As String
    Dim lig As Long, ligEnt As Long, nbMP As Long, iMic As Long, kk As Long, col As Long, ligCalc As Long
    Dim colMin As Long, ligLogo As Long, shL As Shape
    Dim colComb As Long, colDiam As Long, colRet As Long, colReel As Long, colAlt As Long, colVerif As Long, colIncl As Long, colAng As Long
    Dim ligPlat As Long, ligTitreP As Long, ligAcier As Long, ligPieu As Long, ligTab As Long, txt As String

    On Error GoTo Erreur
    If mNoteEnCours Then Exit Sub
    mNoteEnCours = True                      ' pas de recréation par l'activation de la feuille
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
        If txt = "PROFONDEUR MINIMALE REQUISE (m)" Then colMin = col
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

    ' --- Tableau de définition des micropieux (disposition du modèle GEOSKILLS) ---
    ' B n°, C type, D:H charges (G, Q, V ELS car, V ELS QP, V ELU fond), I diamètre,
    ' J longueur forée, K:L tube (diamètre ext., épaisseur), M platine ; colonnes d'aide
    ' masquées X:Z (masse de la platine, volumes de coulis et de déblais par micropieu)
    etape = "tableau des micropieux"
    lig = lig + 6
    ligLogo = lig
    wsNote.Rows(lig).RowHeight = 70
    wsNote.Range("B" & lig & ":D" & lig).Merge
    With wsNote.Range("E" & lig & ":M" & lig)
        .Merge
        .Value = "TABLEAU DE DÉFINITION DES MICROPIEUX"
        .Font.Size = 16
        .Font.Underline = xlUnderlineStyleSingle
        .HorizontalAlignment = xlCenter
        .VerticalAlignment = xlCenter
    End With
    wsNote.Range("B" & lig & ":M" & lig).BorderAround xlDouble
    lig = lig + 1
    wsNote.Range("B" & lig).Value = "Date :"
    wsNote.Range("C" & lig & ":D" & lig).Merge
    wsNote.Range("C" & lig).Formula = "=" & DONNEES & "$H$4"
    wsNote.Range("C" & lig).NumberFormat = "dd/mm/yyyy"
    wsNote.Range("C" & lig).HorizontalAlignment = xlCenter
    With wsNote.Range("E" & lig & ":M" & lig)
        .Merge
        .Formula = "=UPPER(" & DONNEES & "$C$9)&IF(" & DONNEES & "$C$8<>"""","" - ""&" & DONNEES & "$C$8,"""")"
        .HorizontalAlignment = xlCenter
    End With
    wsNote.Rows(lig).RowHeight = 24
    wsNote.Range("B" & lig & ":M" & lig).VerticalAlignment = xlCenter
    wsNote.Range("B" & lig & ":M" & lig).BorderAround xlDouble
    ' en-tête sur 3 lignes : groupes, intitulés, unités
    ligTab = lig + 2
    With wsNote
        .Range("B" & ligTab).Value = "N° pieu"
        .Range("C" & ligTab).Value = "Type micropieu"
        .Range("D" & ligTab).Value = "Combinaisons de charges"
        .Range("I" & ligTab).Value = ChrW(934) & " micropieu"
        .Range("J" & ligTab).Value = "Longueur forée (/PFT)"
        .Range("K" & ligTab).Value = "Tube métallique"
        .Range("M" & ligTab).Value = "Platine"
        .Range("D" & ligTab + 1 & ":H" & ligTab + 1).Value = Array("G", "Q", "V(ELS Car)", "V(ELS QP)", "V(ELU Fond)")
        .Range("K" & ligTab + 1 & ":L" & ligTab + 1).Value = Array(ChrW(934) & "ext [mm]", "épaisseur [mm]")
        .Range("D" & ligTab + 2 & ":M" & ligTab + 2).Value = Array("kN", "kN", "kN", "kN", "kN", "[m]", "[m]", "", "", "[mm]")
        .Range("B" & ligTab & ":B" & ligTab + 2).Merge
        .Range("C" & ligTab & ":C" & ligTab + 2).Merge
        .Range("D" & ligTab & ":H" & ligTab).Merge
        .Range("I" & ligTab & ":I" & ligTab + 1).Merge
        .Range("J" & ligTab & ":J" & ligTab + 1).Merge
        .Range("K" & ligTab & ":L" & ligTab).Merge
        .Range("K" & ligTab + 1 & ":K" & ligTab + 2).Merge
        .Range("L" & ligTab + 1 & ":L" & ligTab + 2).Merge
        .Range("M" & ligTab & ":M" & ligTab + 1).Merge
        For kk = 0 To 2                      ' V en indice : (ELS Car), (ELS QP), (ELU Fond)
            With .Range("F" & ligTab + 1).Offset(0, kk)
                .Characters(2, Len(.Value) - 1).Font.Subscript = True
            End With
        Next kk
        With .Range("B" & ligTab & ":M" & ligTab + 2)
            .Font.Bold = True
            .Font.Color = RGB(255, 255, 255)
            .Interior.Color = 8139520        ' Bleu Foncé (charte)
            .HorizontalAlignment = xlCenter
            .VerticalAlignment = xlCenter
            .WrapText = True
            .Borders.LineStyle = xlContinuous
            .Borders.Color = RGB(255, 255, 255)
        End With
    End With
    ' coefficients des volumes (saisis dans le récapitulatif des quantités, plus bas)
    Dim ligCoef As Long, kCoulis As String, kFois As String, ligQ As Long, l1 As Long, l2 As Long
    ligQ = ligTab + 2 + Application.Max(nbMP, 1) + 4          ' titre du récapitulatif
    ligCoef = ligQ + 6                                        ' coefficients sous le récapitulatif
    kCoulis = "$H$" & ligCoef
    kFois = "$H$" & ligCoef + 1
    ' lignes des micropieux
    For iMic = 1 To nbMP
        lig = ligTab + 2 + iMic
        ligCalc = ligEnt + 2 + iMic                       ' ligne du micropieu dans « Calcul Portance »
        wsNote.Range("B" & lig).Formula = "=" & CALCUL & "$A$" & ligCalc
        wsNote.Range("C" & lig).Formula = "=IFERROR(""Type ""&TRIM(MID(" & DONNEES & "$D$" & ligPieu & ",SEARCH(""type ""," & _
            DONNEES & "$D$" & ligPieu & ")+5,10))," & DONNEES & "$D$" & ligPieu & ")"
        wsNote.Range("D" & lig).Formula = "=N(" & CALCUL & "$B$" & ligCalc & ")"   ' G (Gstr max)
        wsNote.Range("E" & lig).Formula = "=N(" & CALCUL & "$D$" & ligCalc & ")"   ' Q (Qmax)
        For kk = 0 To 2                      ' V : plus grande de Vmax et Vmin
            If colComb > 0 Then wsNote.Cells(lig, 6 + kk).Formula = "=MAX(N(" & CALCUL & wsCalc.Cells(ligCalc, colComb + 2 * kk).Address & _
                "),N(" & CALCUL & wsCalc.Cells(ligCalc, colComb + 2 * kk + 1).Address & "))"
        Next kk
        If colDiam > 0 Then wsNote.Range("I" & lig).Formula = "=" & CALCUL & wsCalc.Cells(ligCalc, colDiam).Address
        ' longueur forée : profondeur réelle (arrondie aux 10 cm, inclinaison comprise)
        If colReel > 0 Then wsNote.Range("J" & lig).Formula = "=" & CALCUL & wsCalc.Cells(ligCalc, colReel).Address
        wsNote.Range("K" & lig).Formula = "=N(" & DONNEES & "$D$" & ligAcier + 2 & ")"
        wsNote.Range("L" & lig).Formula = "=N(" & DONNEES & "$D$" & ligAcier + 3 & ")"
        If ligPlat > 0 Then
            txt = VERIF & "$R$" & ligPlat + 2 + iMic
        Else
            txt = DONNEES & "$D$" & ligAcier + 15
        End If
        ' platine : « Platine carrée 150 x 150 mm - ép. 15 mm » -> 150x150x15
        wsNote.Range("M" & lig).Formula = "=IFERROR(TRIM(MID(" & txt & ",SEARCH(""carrée""," & txt & ")+7,SEARCH("" x""," & txt & _
            ")-SEARCH(""carrée""," & txt & ")-7))&""x""&TRIM(MID(" & txt & ",SEARCH(""carrée""," & txt & ")+7,SEARCH("" x""," & txt & _
            ")-SEARCH(""carrée""," & txt & ")-7))&""x""&TRIM(SUBSTITUTE(MID(" & txt & ",SEARCH(""ép.""," & txt & ")+3,10),""mm"",""""))," & _
            txt & "&"""")"
        ' colonnes d'aide (masquées) : masse de la platine (kg) = a x a x ép. (mm) x 7,85e-6 ;
        ' coulis = (pi Phi²/4 - As) x L x coefficient ; déblais = pi Phi²/4 x L
        wsNote.Range("X" & lig).Formula = "=IFERROR(VALUE(LEFT(M" & lig & ",FIND(""x"",M" & lig & ")-1))^2*VALUE(MID(M" & lig & _
            ",FIND(""x"",M" & lig & ",FIND(""x"",M" & lig & ")+1)+1,6))*7.85/1000000,0)"
        wsNote.Range("Y" & lig).Formula = "=MAX(PI()*N(I" & lig & ")^2/4-N(" & DONNEES & "$D$" & ligAcier + 5 & _
            ")/1000000,0)*N(J" & lig & ")*N(" & kCoulis & ")"
        wsNote.Range("Z" & lig).Formula = "=PI()*N(I" & lig & ")^2/4*N(J" & lig & ")"
    Next iMic
    lig = ligTab + 2 + Application.Max(nbMP, 1)
    l1 = ligTab + 3: l2 = lig
    With wsNote.Range("B" & l1 & ":M" & l2)
        .Borders.LineStyle = xlContinuous
        .HorizontalAlignment = xlCenter
        .VerticalAlignment = xlCenter
        .Interior.Color = COUL_CALCUL
    End With
    wsNote.Range("B" & l1 & ":B" & l2).Font.Bold = True
    wsNote.Range("D" & l1 & ":H" & l2).NumberFormat = "0.0"
    wsNote.Range("I" & l1 & ":I" & l2).NumberFormat = "0.00"
    wsNote.Range("J" & l1 & ":L" & l2).NumberFormat = "0.0"
    wsNote.Range("B" & ligTab & ":M" & l2).BorderAround xlContinuous, xlMedium
    wsNote.Rows(ligTab).RowHeight = 30
    wsNote.Columns("X:Z").Hidden = True
    wsNote.Range("B" & lig + 2).Value = "G, Q : descente de charges (Gstr max, Qmax) ; V : charges verticales de calcul en tête " & _
        "(plus grande de Vmax et Vmin), « Calcul Portance » ; longueur forée : profondeur réelle (arrondie aux 10 cm " & _
        "supérieurs, inclinaison comprise)."
    wsNote.Range("B" & lig + 2).Font.Italic = True
    wsNote.Range("B" & lig + 2).Font.Size = 9

    ' --- Récapitulatif des quantités, en colonnes : micropieux (B:F), acier des tubes (G:H),
    ' acier des platines (I:J), terrassement (K:M) ; titre, groupes, intitulés, unités, valeurs ---
    etape = "récapitulatif des quantités"
    lig = ligQ
    With wsNote.Range("B" & lig & ":M" & lig)
        .Merge
        .Value = "RÉCAPITULATIF DES QUANTITÉS"
        .Font.Bold = True
        .Font.Size = 12
        .HorizontalAlignment = xlCenter
        .Interior.Color = 5898259             ' Bleu Nuit (charte)
        .Font.Color = RGB(255, 255, 255)
    End With
    With wsNote
        .Range("B" & lig + 1).Value = "Micropieux"
        .Range("G" & lig + 1).Value = "Acier (tubes)"
        .Range("I" & lig + 1).Value = "Platines"
        .Range("K" & lig + 1).Value = "Terrassement"
        .Range("B" & lig + 1 & ":F" & lig + 1).Merge
        .Range("G" & lig + 1 & ":H" & lig + 1).Merge
        .Range("I" & lig + 1 & ":J" & lig + 1).Merge
        .Range("K" & lig + 1 & ":M" & lig + 1).Merge
        .Range("B" & lig + 2 & ":M" & lig + 2).Value = Array("Nombre", "Lmax", "Lmin", "Lmoyen", "Longueur totale", _
            "Masse linéique du tube", "Acier total des tubes", "Acier par platine", "Acier total des platines", _
            "Volume coulis", "Volume déblais", "Volume foisonné")
        .Range("B" & lig + 3 & ":M" & lig + 3).Value = Array("[u]", "[m]", "[m]", "[m]", "[m]", "[kg/m]", "[kg]", "[kg]", "[kg]", _
            "[m³]", "[m³]", "[m³]")
        With .Range("B" & lig + 1 & ":M" & lig + 3)
            .Font.Bold = True
            .Font.Color = RGB(255, 255, 255)
            .Interior.Color = 8139520        ' Bleu Foncé (charte)
            .HorizontalAlignment = xlCenter
            .VerticalAlignment = xlCenter
            .WrapText = True
            .Borders.LineStyle = xlContinuous
            .Borders.Color = RGB(255, 255, 255)
        End With
        ' valeurs
        .Range("B" & lig + 4).Formula = "=COUNTA(B" & l1 & ":B" & l2 & ")"
        .Range("C" & lig + 4).Formula = "=IFERROR(MAX(J" & l1 & ":J" & l2 & "),0)"
        .Range("D" & lig + 4).Formula = "=IFERROR(MIN(J" & l1 & ":J" & l2 & "),0)"
        .Range("E" & lig + 4).Formula = "=IFERROR(AVERAGE(J" & l1 & ":J" & l2 & "),0)"
        .Range("F" & lig + 4).Formula = "=SUM(J" & l1 & ":J" & l2 & ")"
        ' tube : section d'acier As (mm², « Données du projet ») x 7 850 kg/m3 ; total = x longueur totale
        .Range("G" & lig + 4).Formula = "=N(" & DONNEES & "$D$" & ligAcier + 5 & ")*7.85/1000"
        .Range("H" & lig + 4).Formula = "=G" & lig + 4 & "*F" & lig + 4
        .Range("I" & lig + 4).Formula = "=IF(MAX(X" & l1 & ":X" & l2 & ")=MIN(X" & l1 & ":X" & l2 & "),MAX(X" & l1 & ":X" & l2 & _
            "),TEXT(MIN(X" & l1 & ":X" & l2 & "),""0.0"")&"" à ""&TEXT(MAX(X" & l1 & ":X" & l2 & "),""0.0""))"
        .Range("J" & lig + 4).Formula = "=SUM(X" & l1 & ":X" & l2 & ")"
        .Range("K" & lig + 4).Formula = "=SUM(Y" & l1 & ":Y" & l2 & ")"
        .Range("L" & lig + 4).Formula = "=SUM(Z" & l1 & ":Z" & l2 & ")"
        .Range("M" & lig + 4).Formula = "=L" & lig + 4 & "*N(" & kFois & ")"
        With .Range("B" & lig + 4 & ":M" & lig + 4)
            .HorizontalAlignment = xlCenter
            .Borders.LineStyle = xlContinuous
            .Interior.Color = COUL_CALCUL
            .Font.Bold = True
        End With
        .Range("B" & lig + 4).NumberFormat = "0"
        .Range("C" & lig + 4 & ":D" & lig + 4 & ",F" & lig + 4).NumberFormat = "0.0"
        .Range("E" & lig + 4 & ":G" & lig + 4).NumberFormat = "0.00"
        .Range("E" & lig + 4).NumberFormat = "0.00"
        .Range("F" & lig + 4).NumberFormat = "0.0"
        .Range("H" & lig + 4 & ":J" & lig + 4).NumberFormat = "0.0"
        .Range("K" & lig + 4 & ":M" & lig + 4).NumberFormat = "0.00"
        .Range("B" & lig & ":M" & lig + 4).BorderAround xlContinuous, xlMedium
        .Rows(lig + 2).RowHeight = 30
    End With
    ' coefficients des volumes (à saisir, en vert)
    QteLigne wsNote, ligCoef, "Coefficient de surconsommation du coulis", "1.5", "", "0.00"
    QteLigne wsNote, ligCoef + 1, "Coefficient de foisonnement des déblais", "1.3", "", "0.00"
    wsNote.Range("H" & ligCoef).Value = 1.5
    wsNote.Range("H" & ligCoef + 1).Value = 1.3
    wsNote.Range("H" & ligCoef & ":H" & ligCoef + 1).Interior.Color = 8964355   ' Vert Émeraude (saisie)
    lig = ligCoef + 1
    wsNote.Range("B" & lig + 2).Value = "Tube : As x 7 850 kg/m³ x longueur totale ; platine : a x a x ép. x 7 850 kg/m³ (trou du tube non déduit) ; coulis = (" & ChrW(960) & " " & _
        ChrW(934) & "²/4 - As) x L x coefficient ; déblais = " & ChrW(960) & " " & ChrW(934) & "²/4 x L ; foisonné = déblais x coefficient."
    wsNote.Range("B" & lig + 2).Font.Italic = True
    wsNote.Range("B" & lig + 2).Font.Size = 9

    ' --- Mise en forme et impression ---
    etape = "mise en forme"
    wsNote.Columns("A").ColumnWidth = 3
    wsNote.Columns("B").ColumnWidth = 34
    wsNote.Columns("C").ColumnWidth = 14
    wsNote.Columns("D").ColumnWidth = 30
    wsNote.Columns("E:M").ColumnWidth = 12
    On Error Resume Next                     ' charte graphique : titres remplis, couleurs, police 10
    Application.Run "AppliquerCharte", wsNote, 13
    On Error GoTo Erreur
    On Error Resume Next
    ' logos : en haut à gauche (B1:B2) et dans le cartouche du tableau des micropieux
    PoserLogo wsNote, wsNote.Range("B1:B2"), "LogoNote"
    If ligLogo > 0 Then PoserLogo wsNote, wsNote.Range("B" & ligLogo & ":D" & ligLogo), "LogoTableau"
    With wsNote.PageSetup
        .Orientation = xlLandscape
        .Zoom = False
        .FitToPagesWide = 1
        .FitToPagesTall = False
        .CenterFooter = "Note de calcul - micropieux - page &P / &N"
    End With
    ' note à jour ; recréée à son activation après une modification des autres feuilles
    ActiveWorkbook.Names.Add Name:="Note_ARecreer", RefersTo:="=FALSE", Visible:=False
    InstallerCodeActivationNote wsNote
    Application.Run "MettreAJourIndices"     ' feuille « Indices » (historique de l'outil), si le module est importé
    On Error GoTo Erreur
    wsNote.Activate
Fin:
    mNoteEnCours = False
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

' Logo déjà présent dans une autre feuille : image nommée « LogoGeoskills », sinon 1re image
' (photo ou image liée) de « Données du projet », puis des autres feuilles ; Nothing sinon
Private Function LogoExistant(sauf As Worksheet) As Shape
    Dim w As Worksheet, sh As Shape, passe As Long
    On Error Resume Next
    For passe = 1 To 3
        For Each w In ActiveWorkbook.Worksheets
            If Not w Is sauf And (passe <> 2 Or w.Name = "Données du projet") Then
                For Each sh In w.Shapes
                    If passe = 1 Then
                        If sh.Name = "LogoGeoskills" Then Set LogoExistant = sh: Exit Function
                    ElseIf sh.Type = msoPicture Or sh.Type = msoLinkedPicture Then
                        Set LogoExistant = sh: Exit Function
                    End If
                Next sh
            End If
        Next w
    Next passe
End Function

' Logo posé dans la zone (nom de l'image : nomLogo) : 1) fichier du logo (dossier du
' classeur, ou logo intégré au code : module LogoIntegre) ; 2) copie, en image, du logo
' d'une autre feuille (« Données du projet »), collée sur la feuille activée ; sinon
' message avec la cause dans la 1re cellule de la zone
Private Sub PoserLogo(ws As Worksheet, zone As Range, nomLogo As String)
    Dim sh As Shape, src As Shape, f As String, diag As String, k As Long
    On Error Resume Next
    For k = ws.Shapes.Count To 1 Step -1
        If ws.Shapes(k).Name = nomLogo Then ws.Shapes(k).Delete
    Next k
    If zone.Height < 40 Then zone.Rows.RowHeight = 30
    Err.Clear
    f = ChercherLogo(DossierClasseur())          ' module DonneesProjet
    If Err.Number <> 0 Then diag = diag & " recherche du fichier : " & Err.Description & " ;": Err.Clear
    If f <> "" Then
        Set sh = ws.Shapes.AddPicture(f, msoFalse, msoTrue, zone.Left, zone.Top, -1, -1)
        If Err.Number <> 0 Then diag = diag & " insertion de " & f & " : " & Err.Description & " ;": Err.Clear
    Else
        diag = diag & " aucun fichier (dossier : " & DossierClasseur() & ") ;"
    End If
    If sh Is Nothing Then
        Set src = LogoExistant(ws)
        If src Is Nothing Then
            diag = diag & " aucun logo dans les autres feuilles ;"
        Else
            ws.Activate                          ' collage possible seulement sur la feuille active
            src.CopyPicture xlScreen, xlPicture
            zone.Cells(1, 1).Select
            ws.Paste
            If Err.Number <> 0 Then
                diag = diag & " copie du logo de « " & src.Parent.Name & " » : " & Err.Description & " ;": Err.Clear
            Else
                Set sh = ws.Shapes(Selection.Name)
            End If
            Application.CutCopyMode = False
        End If
    End If
    If Not sh Is Nothing Then
        sh.Name = nomLogo
        sh.LockAspectRatio = msoTrue
        sh.Height = zone.Height - 10
        If sh.Width > zone.Width - 10 Then sh.Width = zone.Width - 10
        sh.Left = zone.Left + 5
        sh.Top = zone.Top + (zone.Height - sh.Height) / 2
        sh.Placement = xlMove
        zone.Cells(1, 1).ClearContents
    Else
        With zone.Cells(1, 1)                    ' message : cause de l'absence du logo
            .Value = "Logo non inséré :" & diag
            .Font.Size = 8
            .Font.Italic = True
            .WrapText = True
        End With
    End If
End Sub

' Note marquée à recréer (descente de charges, « Données du projet », « Calcul Portance »
' modifiées : nom Note_ARecreer, voir MarquerVerificationARecreer)
Public Sub MarquerNoteARecreer()
    On Error Resume Next
    ActiveWorkbook.Names.Add Name:="Note_ARecreer", RefersTo:="=TRUE", Visible:=False
End Sub

' À l'activation de la feuille « Note de calcul » (code de la feuille) : recréée si une
' autre feuille a été modifiée depuis sa création
Public Sub VerifierNote(ws As Worksheet)
    Dim v As Variant
    If mNoteEnCours Then Exit Sub
    On Error Resume Next
    v = ws.Evaluate("Note_ARecreer")
    On Error GoTo 0
    If IsError(v) Then Exit Sub
    If CStr(v) = "True" Or CStr(v) = "Vrai" Or CStr(v) = "VRAI" Or CStr(v) = "TRUE" Then CreerNoteDeCalcul
End Sub

' Code de la feuille « Note de calcul » : Worksheet_Activate -> VerifierNote (accès au
' projet VBA requis ; sinon, relancer CreerNoteDeCalcul à la main)
Private Sub InstallerCodeActivationNote(ws As Worksheet)
    Dim cm As Object, texte As String
    On Error GoTo Fin
    Set cm = ws.Parent.VBProject.VBComponents(ws.CodeName).CodeModule
    If cm.CountOfLines > 0 Then texte = cm.Lines(1, cm.CountOfLines)
    If InStr(1, texte, "VerifierNote", vbTextCompare) = 0 Then
        cm.AddFromString "Private Sub Worksheet_Activate()" & vbCrLf & _
            "    VerifierNote Me" & vbCrLf & "End Sub"
    End If
Fin:
End Sub

' Récapitulatif des quantités : ligne de section (Micropieux, Platines, Terrassement)
Private Sub QteSection(ws As Worksheet, r As Long, texte As String)
    With ws.Range("B" & r & ":I" & r)
        .Merge
        .Value = texte
        .Font.Bold = True
        .Interior.Color = RGB(221, 235, 247)
        .Borders.LineStyle = xlContinuous
    End With
End Sub

' Récapitulatif des quantités : désignation (B:G), quantité (H), unité (I)
Private Sub QteLigne(ws As Worksheet, r As Long, texte As String, formule As String, unite As String, fmt As String)
    ws.Range("B" & r & ":G" & r).Merge
    ws.Range("B" & r).Value = texte
    If Left(formule, 1) = "=" Then ws.Range("H" & r).Formula = formule Else ws.Range("H" & r).Value = formule
    ws.Range("I" & r).Value = unite
    ws.Range("H" & r).NumberFormat = fmt
    ws.Range("H" & r & ":I" & r).HorizontalAlignment = xlCenter
    ws.Range("B" & r & ":I" & r).Borders.LineStyle = xlContinuous
End Sub
