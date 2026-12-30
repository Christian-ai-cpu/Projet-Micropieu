Attribute VB_Name = "MatriceMicropieux"
Option Explicit
' Couleurs de la charte graphique GEOSKILLS (Bleu Nuit, Bleu Foncé, Bleu Océan, Vert Émeraude ; module Charte)
Private Const COUL_ENTETE As Long = 5898259        ' RGB(19, 0, 90) : Bleu Nuit, 1re couleur de la charte (en-têtes, texte blanc)
Private Const COUL_SAISIE As Long = 8964355        ' RGB(3, 201, 136) : Vert Émeraude (cellules à saisir)
Private Const COUL_CALCUL As Long = 16777215       ' RGB(255, 255, 255) : Blanc (valeurs calculées)

' Module « Matrice des micropieux » : sous les tableaux de descente de charges des murs
' (à partir de la ligne LIGNE_MATRICE), répartition des charges des murs sur les
' micropieux (titre en L, collé au tableau, lignes vides au-dessus).
'   L+1 à L+3 : tableau Élément / Poids volumique (kN/m3) / Base b (m) / Hauteur h (m)
'               avec une ligne Massif (carré b x b, hauteur h) et une ligne Longrine
'               (section b x h)
'   L+5       : charges des murs, matrice n x 3 (n = nombre de murs, G1) : Mur 01,
'               Mur 02, ... avec G et Q (kN/ml) et G poteaux (kN) du récapitulatif de
'               chaque mur
'   plus bas  : matrice m x n des longueurs de murs reprises par chaque micropieu
'               (m = nombre de micropieux, K1 ; lignes MP1, MP2, ..., colonnes Mur 01,
'               Mur 02, ...) : longueurs saisies (vides = 0), sans ligne des longueurs Li ; les
'               valeurs peuvent être modifiées ; à côté, matrice IDENTIFICATION POTEAU
'               (0 / 1 par micropieu et par mur : 1 = charge des poteaux du mur ajoutée) ;
'               puis, à droite :
'               CHARGES DES MURS G (kN) = longueurs x G (kN/ml) + identification x G
'               poteaux (kN) ; Q (kN) = longueurs x Q (kN/ml) ;
'               STRUCTURE GC : M (massif) ou L (longrine) ;
'               POIDS MASSIF (kN) = poids volumique x b² x h (si M, sinon 0) ;
'               POIDS LONGRINE (kN) = poids volumique x section x longueur, longueur =
'               somme des longueurs de murs de la ligne du micropieu / 2 (si L, sinon 0) ;
'               POIDS TOTAL ÉLÉMENTAIRE DDC : G = G des murs + massif + longrine, Q ;
'               CHARGES DE L'EAU EB (basses eaux), EH (hautes eaux), EE (eaux
'               exceptionnelles) en kN, à saisir : colonnes créées seulement s'il y a
'               une nappe phréatique (« Données du projet », D44) ;
'               CHARGE DU TALUS en fin de tableau : H0 (kN) et M0 (kN.m) en tête de
'               chaque micropieu, à saisir (repris dans « Vérification structurelle »).
' Les saisies (dimensions, longueurs de la matrice, choix M / L,
' charges de l'eau, charge du talus)
' sont conservées quand le tableau est recréé (nombre de murs ou de micropieux changé).
' Appelé par DupliquerMurs (nombre de murs, G1) et quand K1 change (CodeFeuille.txt) ;
' met ensuite à jour la vérification de la profondeur des micropieux de « Calcul et
' vérification » (ActualiserVerificationProfondeur, module CalculFondation).

Public Const LIGNE_MATRICE As Long = 82             ' titre du tableau (sans ligne insérée)
Public Const TITRE_MATRICE As String = "RÉPARTITION DES CHARGES DES MURS SUR LES MICROPIEUX"
Public Const CELLULE_NB_MICROPIEUX As String = "K1"

' Charte GEOSKILLS : saisies en vert émeraude clair, valeurs calculées en
' bleu très clair, en-têtes en bleu océan clair, titres en bleu nuit

' ConstruireMatrice en calcul suspendu (un seul recalcul à la fin, module Charte)
Public Sub ConstruireMatrice(Optional ws As Worksheet)
    Dim numErr As Long, descErr As String
    On Error Resume Next
    Application.Run "SuspendreCalcul"
    Err.Clear
    ConstruireMatrice_Calcul ws
    numErr = Err.Number: descErr = Err.Description
    Application.Run "ReprendreCalcul"
    On Error GoTo 0
    If numErr <> 0 Then Err.Raise numErr, , descErr
End Sub

Private Sub ConstruireMatrice_Calcul(Optional ws As Worksheet)
    Dim n As Long, m As Long, i As Long, j As Long, L As Long, r0 As Long, rG As Long
    Dim nOld As Long, mOld As Long, r0Old As Long, x0 As Long, r As Long, derniere As Long
    Dim mat() As Variant, gc() As Variant, dims As Variant, dimsN() As Variant, eau() As Variant
    Dim ligne As String, cG As String, cQ As String, c As Range, evenements As Boolean
    Dim nappe As Boolean, f As Worksheet, xf As Long, xt As Long, talus() As Variant, cT As Long
    Dim pot() As Variant, x0Old As Long, cP As String, ligneP As String, cLo As Long, cIo As Long
    Dim typeF As String, isolee As Boolean, nom As String, nL As Long, nP As Long, fG As String, fQ As String
    Dim nE As Long, nLo As Long, nIo As Long, v As Variant

    If ws Is Nothing Then Set ws = ActiveSheet
    L = LigneMatrice(ws)                     ' titre du tableau (décalé si des lignes sont insérées)
    n = NbTableaux(ws)                       ' murs (+ poteaux en fondation mixte)
    m = Val(ws.Range(CELLULE_NB_MICROPIEUX).Value)
    If m < 1 Then m = 1

    evenements = Application.EnableEvents
    Application.ScreenUpdating = False
    Application.EnableEvents = False
    On Error GoTo Fin

    ' --- Saisies existantes, conservées ---
    ReDim mat(1 To m, 1 To n)
    ReDim gc(1 To m)
    ReDim eau(1 To m, 1 To 3)
    ReDim talus(1 To m, 1 To 2)
    ReDim pot(1 To m, 1 To n)
    dims = ws.Range("C" & L + 1 & ":E" & L + 3).Value
    If Left(CStr(ws.Range("B" & L + 1).Value), 7) <> "Élément" Then
        ' Ancienne disposition (gamma ; massif l, b, h ; longrine b, h) : conversion
        ReDim dimsN(1 To 3, 1 To 3)
        dimsN(2, 1) = dims(1, 1): dimsN(2, 2) = dims(2, 1): dimsN(2, 3) = dims(2, 3)
        dimsN(3, 1) = dims(1, 1): dimsN(3, 2) = dims(3, 1): dimsN(3, 3) = dims(3, 2)
        dims = dimsN
    End If
    Do While Left(CStr(ws.Range("B" & L + 6 + nOld).Value), 4) = "Mur " Or _
            Left(CStr(ws.Range("B" & L + 6 + nOld).Value), 4) = "Pot "
        nOld = nOld + 1
    Loop
    r0Old = L + 8 + nOld
    If CStr(ws.Range("B" & r0Old).Value) = "N° MICROPIEU" Then
        Do While Left(CStr(ws.Range("B" & r0Old + 2 + mOld).Value), 2) = "MP"
            mOld = mOld + 1
        Loop
        ' Blocs de l'ancien tableau repérés par leur en-tête : longueurs des murs,
        ' identification des poteaux, charges (1re colonne des résultats)
        cLo = 0: cIo = 0: x0Old = 0
        For j = 3 To 3 + 2 * nOld
            If Left(CStr(ws.Cells(r0Old, j).Value), 9) = "LONGUEURS" Then cLo = j
            If Left(CStr(ws.Cells(r0Old, j).Value), 14) = "IDENTIFICATION" Then cIo = j
            If Left(CStr(ws.Cells(r0Old, j).Value), 11) = "CHARGES DES" Then x0Old = j: Exit For
        Next j
        If x0Old = 0 Then x0Old = 3 + nOld
        ' largeur de chaque bloc de l'ancien tableau (lecture limitée à son bloc)
        nLo = 0: nIo = 0
        If cLo > 0 Then nLo = IIf(cIo > cLo, cIo, x0Old) - cLo
        If cIo > 0 Then nIo = x0Old - cIo
        For i = 1 To Application.Min(m, mOld)
            For j = 1 To n
                If j <= nLo Then
                    Set c = ws.Cells(r0Old + 1 + i, cLo - 1 + j)
                    If Not c.HasFormula And IsNumeric(c.Value) Then mat(i, j) = c.Value
                End If
                If j <= nIo Then
                    v = ws.Cells(r0Old + 1 + i, cIo - 1 + j).Value
                    If CStr(v) = "0" Or CStr(v) = "1" Then pot(i, j) = v   ' identification 0 / 1 seulement
                End If
            Next j
            gc(i) = ws.Cells(r0Old + 1 + i, x0Old + 2).Value
            For j = 1 To 3                   ' eau EB, EH, EE
                eau(i, j) = ws.Cells(r0Old + 1 + i, x0Old + 6 + j).Value
            Next j
        Next i
        ' Charge du talus H0, M0 saisies (colonnes repérées par leur en-tête)
        For j = 3 To 250
            If CStr(ws.Cells(r0Old, j).Value) = "EFFORTS HORIZONTAUX ET/OU MOMENT EN TÊTE" Or CStr(ws.Cells(r0Old, j).Value) = "CHARGE DU TALUS" Then cT = j: Exit For
        Next j
        If cT > 0 Then
            For i = 1 To Application.Min(m, mOld)
                talus(i, 1) = ws.Cells(r0Old + 1 + i, cT).Value
                talus(i, 2) = ws.Cells(r0Old + 1 + i, cT + 1).Value
            Next i
        End If
    End If

    ' --- Ancien tableau effacé (lignes à partir du titre, L) ---
    derniere = ws.Cells(ws.Rows.Count, "B").End(xlUp).Row
    If derniere < L + 200 Then derniere = L + 200
    ws.Range(ws.Rows(L), ws.Rows(derniere)).Clear

    ' --- Présence de nappe phréatique (« Données du projet », D44) : sinon eau = 0 ---
    For Each f In ws.Parent.Worksheets
        If f.Name = "Données du projet" Then nappe = (f.Range("D44").Value = "Oui")
    Next f

    ' --- Ligne du récapitulatif G / Q des murs (sous le tableau de chaque mur) ---
    For r = 5 To L - 1
        If CStr(ws.Range("B" & r).Value) = "G (kN/ml)" Or CStr(ws.Range("B" & r).Value) = "G (kN)" Then
            rG = r: Exit For                 ' 1re ligne du récapitulatif (mixte : G (kN) 2 lignes plus bas)
        End If
    Next r

    ' --- Titre et données d'entrée ---
    With ws.Range("B" & L)                   ' titre collé au tableau
        .Value = TITRE_MATRICE
        .Font.Bold = True
        .Font.Size = 12
    End With
    ' Tableau : une ligne par élément (massif carré b x b x h, longrine b x h)
    ws.Range("B" & L + 1 & ":E" & L + 1).Value = _
        Array("Élément", "Poids volumique (kN/m3)", "Base b (m)", "Hauteur h (m)")
    With ws.Range("B" & L + 1 & ":E" & L + 1)
        .Font.Bold = True
        .WrapText = True
        .HorizontalAlignment = xlCenter
        .VerticalAlignment = xlCenter
        .Interior.Color = COUL_ENTETE
    End With
    ws.Range("B" & L + 2).Value = "Massif"
    ws.Range("B" & L + 3).Value = "Longrine"
    For i = 2 To 3
        ws.Range("C" & L + i & ":E" & L + i).Value = _
            Array(IIf(IsEmpty(dims(i, 1)), 25, dims(i, 1)), dims(i, 2), dims(i, 3))
    Next i
    ws.Range("C" & L + 2 & ":E" & L + 3).Interior.Color = COUL_SAISIE
    ws.Range("B" & L + 1 & ":E" & L + 3).Borders.LineStyle = xlContinuous

    ' --- Matrice n x 3 : G et Q (kN/ml) et charge des poteaux G (kN) de chaque mur
    ' (récapitulatif du mur k, colonne C du tableau d'origine + (k - 1) x PAS_MUR) ---
    ' Type de fondation (M1) : semelle isolée -> descente de charges sur les poteaux
    ' (Pot 01, ...), charges en kN, matrice d'identification seule ; semelle filante ->
    ' matrice des longueurs seule ; mixte -> les deux
    typeF = CStr(ws.Range("M1").Value)
    isolee = (typeF = "Semelle isolée")
    nom = IIf(isolee, "Pot ", "Mur ")
    nL = IIf(isolee, 0, n)                    ' colonnes de la matrice des longueurs
    nP = IIf(typeF = "Semelle filante", 0, n) ' colonnes de la matrice d'identification
    ' fondation mixte : murs (nombre G1, longueurs) puis poteaux (P1, identification)
    If typeF = "Mixte" Then
        nL = Application.Min(n, Val(ws.Range("G1").Value))
        nP = n - nL
    End If
    ' colonnes G et Q poteaux (kN) seulement en fondation mixte (poteaux comptés à part) ;
    ' semelle filante ou isolée : poteaux compris dans G et Q de chaque étage
    nE = IIf(typeF = "Mixte", 6, 4)            ' dernière colonne du tableau des murs / poteaux
    If isolee Then
        ws.Range("B" & L + 5 & ":D" & L + 5).Value = Array("POTEAU", "G (kN)", "Q (kN)")
    ElseIf nE = 6 Then
        ws.Range("B" & L + 5 & ":F" & L + 5).Value = Array("MUR / POTEAU", "G (kN/ml)", "Q (kN/ml)", "G (kN)", _
            "Q (kN)")
    Else
        ws.Range("B" & L + 5 & ":D" & L + 5).Value = Array("MUR", "G (kN/ml)", "Q (kN/ml)")
    End If
    For j = 1 To n
        r = L + 5 + j
        ws.Range("B" & r).Value = nom & Format(j, "00")
        If typeF = "Mixte" Then ws.Range("B" & r).Value = IIf(j <= nL, "Mur " & Format(j, "00"), "Pot " & Format(j - nL, "00"))
        If rG > 0 Then
            ws.Range("C" & r).Formula = "=N(" & ws.Cells(rG, 3 + (j - 1) * PAS_MUR).Address & ")"
            ws.Range("D" & r).Formula = "=N(" & ws.Cells(rG + 1, 3 + (j - 1) * PAS_MUR).Address & ")"
            If nE = 6 Then
                ws.Range("E" & r).Formula = "=N(" & ws.Cells(rG + 2, 3 + (j - 1) * PAS_MUR).Address & ")"
                ws.Range("F" & r).Formula = "=N(" & ws.Cells(rG + 3, 3 + (j - 1) * PAS_MUR).Address & ")"
            End If
        End If
    Next j
    ws.Range(ws.Cells(L + 6, 3), ws.Cells(L + 5 + n, nE)).Interior.Color = COUL_CALCUL
    cG = "$C$" & L + 6 & ":$C$" & L + 5 + n
    cQ = "$D$" & L + 6 & ":$D$" & L + 5 + n
    cP = "$E$" & L + 6 & ":$E$" & L + 5 + n

    ' --- Matrice m x n des longueurs et résultats ---
    r0 = L + 8 + n                            ' 1re ligne d'en-tête
    x0 = 3 + nL + nP                          ' 1re colonne après les matrices
    ws.Cells(r0, 2).Value = "N° MICROPIEU"
    ws.Range(ws.Cells(r0, 2), ws.Cells(r0 + 1, 2)).Merge
    If nL > 0 Then
        ws.Cells(r0, 3).Value = "LONGUEURS DES MURS REPRISES PAR LE MICROPIEU (m)"
        If nL > 1 Then ws.Range(ws.Cells(r0, 3), ws.Cells(r0, 2 + nL)).Merge
    End If
    ' Matrice IDENTIFICATION POTEAU (0 / 1) à côté : 1 = charge des poteaux (Pot n en
    ' semelle isolée, poteaux du mur en mixte) ajoutée à la charge du micropieu, 0 = non
    If nP > 0 Then
        ws.Cells(r0, 3 + nL).Value = "IDENTIFICATION POTEAU (0 / 1)"
        If nP > 1 Then ws.Range(ws.Cells(r0, 3 + nL), ws.Cells(r0, 2 + nL + nP)).Merge
    End If
    ws.Cells(r0, x0).Value = IIf(isolee, "CHARGES DES POTEAUX", "CHARGES DES MURS")
    ws.Range(ws.Cells(r0, x0), ws.Cells(r0, x0 + 1)).Merge
    ws.Cells(r0, x0 + 2).Value = "STRUCTURE GC"
    ws.Cells(r0, x0 + 3).Value = "POIDS MASSIF (kN)"
    ws.Cells(r0, x0 + 4).Value = "POIDS LONGRINE (kN)"
    For i = 2 To 4
        ws.Range(ws.Cells(r0, x0 + i), ws.Cells(r0 + 1, x0 + i)).Merge
    Next i
    ws.Cells(r0, x0 + 5).Value = "POIDS TOTAL ÉLÉMENTAIRE DDC"
    ws.Range(ws.Cells(r0, x0 + 5), ws.Cells(r0, x0 + 6)).Merge
    ' Charges de l'eau : colonnes créées seulement s'il y a une nappe phréatique
    xf = x0 + IIf(nappe, 9, 6)               ' dernière colonne avant la charge du talus
    ' Charge du talus (à saisir) en fin de tableau : effort horizontal H0 et moment M0 en
    ' tête de chaque micropieu, repris dans « Vérification structurelle »
    xt = xf + 1
    ws.Cells(r0, xt).Value = "EFFORTS HORIZONTAUX ET/OU MOMENT EN TÊTE"
    ws.Range(ws.Cells(r0, xt), ws.Cells(r0, xt + 1)).Merge
    ws.Range(ws.Cells(r0 + 1, xt), ws.Cells(r0 + 1, xt + 1)).Value = Array("H0 (kN)", "M0 (kN.m)")
    If nappe Then
        ws.Cells(r0, x0 + 7).Value = "CHARGES DE L'EAU (kN)"
        ws.Range(ws.Cells(r0, x0 + 7), ws.Cells(r0, x0 + 9)).Merge
        ws.Range(ws.Cells(r0 + 1, x0 + 7), ws.Cells(r0 + 1, x0 + 9)).Value = Array("EAU EB", "EAU EH", "EAU EE")
    End If
    For j = 1 To nL
        ws.Cells(r0 + 1, 2 + j).Value = "Mur " & Format(j, "00")
    Next j
    For j = 1 To nP
        ws.Cells(r0 + 1, 2 + nL + j).Value = "Pot " & Format(j, "00")
    Next j
    ws.Cells(r0 + 1, x0).Value = "G (kN)"
    ws.Cells(r0 + 1, x0 + 1).Value = "Q (kN)"
    ws.Cells(r0 + 1, x0 + 5).Value = "G (kN)"
    ws.Cells(r0 + 1, x0 + 6).Value = "Q (kN)"

    For i = 1 To m
        r = r0 + 1 + i
        ws.Cells(r, 2).Value = "MP" & i
        For j = 1 To nL
            ' vide par défaut (saisie conservée sinon)
            If Not IsEmpty(mat(i, j)) Then ws.Cells(r, 2 + j).Value = mat(i, j)
        Next j
        ' Identification des poteaux (0 / 1, saisie conservée ; 0 par défaut)
        For j = 1 To nP
            With ws.Cells(r, 2 + nL + j)
                .Value = IIf(IsEmpty(pot(i, j)) Or CStr(pot(i, j)) = "", 0, pot(i, j))   ' 0 par défaut
                .Validation.Delete
                .Validation.Add xlValidateList, xlValidAlertStop, , "0,1"
            End With
        Next j
        If nL > 0 Then ligne = ws.Range(ws.Cells(r, 3), ws.Cells(r, 2 + nL)).Address(False, False)
        If nP > 0 Then ligneP = ws.Range(ws.Cells(r, 3 + nL), ws.Cells(r, 2 + nL + nP)).Address(False, False)
        ' Charges du micropieu :
        '   semelle filante : longueurs x (G, Q des murs, kN/ml) ;
        '   mixte           : idem + identification x G et Q poteaux des murs (kN) ;
        '   semelle isolée  : identification x (G, Q des poteaux Pot n, kN)
        ' (sommes de produits écrites terme à terme : les cases vides valent 0)
        If isolee Then
            fG = SommeProduits(ws, r, 3 + nL, n, "C", L + 6): fQ = SommeProduits(ws, r, 3 + nL, n, "D", L + 6)
        Else
            ' murs : longueurs x G, Q (kN/ml) ; mixte, poteaux (tableaux après les murs) :
            ' identification x G, Q (kN)
            fG = SommeProduits(ws, r, 3, nL, "C", L + 6): fQ = SommeProduits(ws, r, 3, nL, "D", L + 6)
            If nP > 0 Then
                fG = fG & "+" & SommeProduits(ws, r, 3 + nL, nP, "E", L + 6 + nL)   ' G poteaux
                fQ = fQ & "+" & SommeProduits(ws, r, 3 + nL, nP, "F", L + 6 + nL)   ' Q poteaux
            End If
        End If
        ws.Cells(r, x0).Formula = "=IFERROR(" & fG & ","""")"
        ws.Cells(r, x0 + 1).Formula = "=IFERROR(" & fQ & ","""")"
        ' Structure GC : M (massif) ou L (longrine), jamais les deux
        With ws.Cells(r, x0 + 2)
            .Validation.Add xlValidateList, xlValidAlertStop, , "M,L"
            .Value = IIf(IsEmpty(gc(i)), "M", gc(i))
        End With
        ws.Cells(r, x0 + 3).Formula = "=IF(" & ws.Cells(r, x0 + 2).Address(False, False) & "=""M""," & _
            "$C$" & L + 2 & "*$D$" & L + 2 & "^2*$E$" & L + 2 & ",0)"
        ws.Cells(r, x0 + 4).Formula = "=IF(" & ws.Cells(r, x0 + 2).Address(False, False) & "=""L""," & _
            "$C$" & L + 3 & "*$D$" & L + 3 & "*$E$" & L + 3 & "*" & IIf(nL > 0, "SUM(" & ligne & ")", "0") & "/2,0)"
        ws.Cells(r, x0 + 5).Formula = "=N(" & ws.Cells(r, x0).Address(False, False) & ")+" & _
            ws.Cells(r, x0 + 3).Address(False, False) & "+" & ws.Cells(r, x0 + 4).Address(False, False)
        ws.Cells(r, x0 + 6).Formula = "=N(" & ws.Cells(r, x0 + 1).Address(False, False) & ")"
        ' Eau (basses eaux EB, hautes eaux EH, eaux exceptionnelles EE) : 0 sans nappe
        ' phréatique (« Données du projet », D44) ; à saisir sinon
        If nappe Then
            For j = 7 To 9
                If Not IsEmpty(eau(i, j - 6)) Then ws.Cells(r, x0 + j).Value = eau(i, j - 6)   ' vide par défaut
            Next j
        End If
        ' Charge du talus H0, M0 (saisies conservées, 0 par défaut)
        If Not IsEmpty(talus(i, 1)) Then ws.Cells(r, xt).Value = talus(i, 1)       ' vide par défaut
        If Not IsEmpty(talus(i, 2)) Then ws.Cells(r, xt + 1).Value = talus(i, 2)
    Next i

    ' Ligne TOTAL
    r = r0 + 2 + m
    ws.Cells(r, 2).Value = "TOTAL"
    For i = 0 To xf - x0
        If i <> 2 Then ws.Cells(r, x0 + i).Formula = "=SUM(" & _
            ws.Range(ws.Cells(r0 + 2, x0 + i), ws.Cells(r - 1, x0 + i)).Address(False, False) & ")"
    Next i
    For i = 0 To 1                           ' total de la charge du talus
        ws.Cells(r, xt + i).Formula = "=SUM(" & _
            ws.Range(ws.Cells(r0 + 2, xt + i), ws.Cells(r - 1, xt + i)).Address(False, False) & ")"
    Next i
    ws.Range(ws.Cells(r, 2), ws.Cells(r, xt + 1)).Font.Bold = True

    ' --- Mise en forme ---
    With ws.Range(ws.Cells(L + 5, 2), ws.Cells(L + 5 + n, nE))
        .Borders.LineStyle = xlContinuous
        .HorizontalAlignment = xlCenter
    End With
    With ws.Range(ws.Cells(r0, 2), ws.Cells(r, xt + 1))
        .Borders.LineStyle = xlContinuous
        .HorizontalAlignment = xlCenter
        .VerticalAlignment = xlCenter
    End With
    With Union(ws.Range(ws.Cells(L + 5, 2), ws.Cells(L + 5, nE)), _
            ws.Range(ws.Cells(r0, 2), ws.Cells(r0 + 1, xt + 1)))
        .Font.Bold = True
        .Interior.Color = COUL_ENTETE
        .WrapText = True
    End With
    If nL > 0 Then ws.Range(ws.Cells(r0 + 2, 3), ws.Cells(r - 1, 2 + nL)).Interior.Color = COUL_SAISIE
    If nP > 0 Then ws.Range(ws.Cells(r0 + 2, 3 + nL), ws.Cells(r - 1, 2 + nL + nP)).Interior.Color = COUL_SAISIE
    ws.Range(ws.Cells(r0 + 2, x0 + 2), ws.Cells(r - 1, x0 + 2)).Interior.Color = COUL_SAISIE
    ws.Range(ws.Cells(r0 + 2, x0), ws.Cells(r, x0 + 1)).Interior.Color = COUL_CALCUL
    ws.Range(ws.Cells(r0 + 2, x0 + 3), ws.Cells(r, x0 + 6)).Interior.Color = COUL_CALCUL
    If nappe Then                            ' eau à saisir (vert émeraude), total en bleu clair
        ws.Range(ws.Cells(r0 + 2, x0 + 7), ws.Cells(r - 1, x0 + 9)).Interior.Color = COUL_SAISIE
        ws.Range(ws.Cells(r, x0 + 7), ws.Cells(r, x0 + 9)).Interior.Color = COUL_CALCUL
    End If
    ws.Range(ws.Cells(r0 + 2, 3), ws.Cells(r, xt + 1)).NumberFormat = "0.00"
    If nP > 0 Then ws.Range(ws.Cells(r0 + 2, 3 + nL), ws.Cells(r - 1, 2 + nL + nP)).NumberFormat = "0"   ' identification
    ws.Range(ws.Cells(r0 + 2, xt), ws.Cells(r - 1, xt + 1)).Interior.Color = COUL_SAISIE   ' talus
    ws.Range(ws.Cells(r, xt), ws.Cells(r, xt + 1)).Interior.Color = COUL_CALCUL
    ws.Range("C" & L + 2 & ":E" & L + 3).NumberFormat = "0.00"
    ws.Range(ws.Cells(L + 6, 3), ws.Cells(L + 5 + n, nE)).NumberFormat = "0.00"
    ws.Range("C" & L + 2 & ":E" & L + 3).HorizontalAlignment = xlCenter
    ws.Rows(r0).RowHeight = 45

    ' Tableau de vérification de la profondeur des micropieux de « Calcul et
    ' vérification » mis à jour (module CalculFondation, s'il est présent)
    On Error Resume Next
    Application.Run "ActualiserVerificationProfondeur"
    ' puis « Vérification structurelle » recréée avec le nouveau nombre de micropieux
    ' (module VerificationStructurelle ; pas pendant une création de « Calcul Portance »)
    If Not CBool(Application.Run("ReconstructionMatriceEnCours")) Then Application.Run "ActualiserVerificationStructurelle"
    On Error Resume Next                     ' charte graphique : texte blanc des en-têtes, police 10
    Application.Run "AppliquerCharte", ws, 17

Fin:
    Application.EnableEvents = evenements
    Application.ScreenUpdating = True
End Sub

' Somme des produits (case vide = 0) des n cases de la ligne r à partir de la colonne c1
' par les valeurs de la colonne col (lignes l1 à l1 + n - 1, absolues) :
' N(case 1) * $col$l1 + N(case 2) * $col$(l1 + 1) + ...
Private Function SommeProduits(ws As Worksheet, r As Long, c1 As Long, n As Long, col As String, _
        l1 As Long) As String
    Dim j As Long, s As String
    For j = 0 To n - 1
        s = s & IIf(j > 0, "+", "") & "N(" & ws.Cells(r, c1 + j).Address(False, False) & ")*$" & col & "$" & l1 + j
    Next j
    SommeProduits = s
End Function

' Ligne du titre de la matrice des micropieux (« RÉPARTITION DES CHARGES DES MURS SUR LES
' MICROPIEUX », colonne B) de la feuille ws ; 0 si la feuille n'en a pas (ce n'est pas
' une feuille de descente de charges)
Public Function TrouverLigneMatrice(ws As Worksheet) As Long
    Dim v As Variant
    v = Application.Match(TITRE_MATRICE, ws.Range("B1:B3000"), 0)
    If Not IsError(v) Then TrouverLigneMatrice = CLng(v)
End Function

' Ligne du titre de la matrice : celle trouvée, sinon 2 lignes sous le récapitulatif du
' tableau de descente de charges (au moins LIGNE_MATRICE). Des lignes peuvent être
' insérées dans le tableau (InsererElement) : la matrice descend d'autant.
Public Function LigneMatrice(ws As Worksheet) As Long
    Dim r As Long
    r = TrouverLigneMatrice(ws)
    If r > 0 Then
        LigneMatrice = r
    Else
        r = ws.Cells(3000, "B").End(xlUp).Row + 2
        LigneMatrice = Application.WorksheetFunction.Max(LIGNE_MATRICE, r)
    End If
End Function
