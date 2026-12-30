Attribute VB_Name = "DuplicationMurs"
Option Explicit

' Module « Duplication des murs » : le nombre de murs se saisit en G1
' (« Entrez le nombre de murs », créé par la macro du tableau).
' Les murs déjà présents sont conservés avec toutes leurs saisies ; chaque mur ajouté
' est une copie du mur juste avant lui (tableau de la ligne 2 jusqu'au récapitulatif
' G / Q, et pourcentage des ouvertures H1:I1 de ce mur), placée à droite avec une
' colonne vide entre deux tableaux (pas de PAS_MUR colonnes) :
'   mur 1 : B à Q (tableau d'origine), mur 2 : S à AH, mur 3 : AJ à AY, ...
' Nombre diminué : les derniers murs sont supprimés. Le titre « Mur k » (ou « Pot k »
' en semelle isolée) est écrit en ligne 2 au-dessus de chaque tableau.
' Niveau d'étage (C1) et catégorie (E1) restent communs à tous les murs.
' Appelé automatiquement quand G1 change (voir CodeFeuille.txt), ou à la main.
' À lancer après RemplirChargePermanente et RemplirChargeExploitation.

Public Const PAS_MUR As Long = 17          ' 16 colonnes (B à Q) + 1 colonne vide

' DupliquerMurs en calcul suspendu (un seul recalcul à la fin, module Charte)
Public Sub DupliquerMurs(Optional ws As Worksheet)
    Dim numErr As Long, descErr As String
    On Error Resume Next
    Application.Run "SuspendreCalcul"
    Err.Clear
    DupliquerMurs_Calcul ws
    numErr = Err.Number: descErr = Err.Description
    Application.Run "ReprendreCalcul"
    On Error GoTo 0
    If numErr <> 0 Then Err.Raise numErr, , descErr
End Sub

Private Sub DupliquerMurs_Calcul(Optional ws As Worksheet)
    Dim nbMurs As Long, nbAvant As Long, k As Long, derniere As Long, c As Long
    Dim source As Range, colB As String, colP As String, nom As String, t As String

    If ws Is Nothing Then Set ws = ActiveSheet
    nbMurs = NbTableaux(ws)                  ' murs (+ poteaux en fondation mixte)

    Application.ScreenUpdating = False
    Application.EnableEvents = False
    On Error GoTo Fin

    ' Nombre de murs déjà présents : titres « Mur k » / « Pot k » en ligne 2 des copies
    nbAvant = 1
    Do
        t = CStr(ws.Cells(2, 2 + nbAvant * PAS_MUR).Value)
        If Left(t, 4) <> "Mur " And Left(t, 4) <> "Pot " Then Exit Do
        nbAvant = nbAvant + 1
    Loop While nbAvant < 200

    ' Tableau d'origine : de la ligne 2 jusqu'au récapitulatif G / Q
    derniere = ws.Cells(LigneMatrice(ws) - 1, "B").End(xlUp).Row
    ' Semelle isolée (type de fondation en M1) : descente de charges sur les poteaux
    nom = IIf(CStr(ws.Range("M1").Value) = "Semelle isolée", "Pot ", "Mur ")

    ' Murs en trop (nombre diminué) : effacés, à droite du dernier mur gardé, au-dessus
    ' de la matrice des micropieux (recréée ensuite)
    If nbAvant > nbMurs Then
        ws.Range(ws.Cells(1, 2 + nbMurs * PAS_MUR - 1), ws.Cells(LigneMatrice(ws) - 1, _
            ws.Columns.Count)).Clear
        nbAvant = nbMurs
    End If

    ' Murs ajoutés : chacun recopié du mur juste avant lui (toutes ses
    ' caractéristiques et saisies), les murs existants sont conservés tels quels
    For k = nbAvant To nbMurs - 1
        Set source = ws.Range(ws.Cells(2, 2 + (k - 1) * PAS_MUR), ws.Cells(derniere, 17 + (k - 1) * PAS_MUR))
        ws.Range(ws.Cells(1, 2 + k * PAS_MUR - 1), ws.Cells(derniere, 17 + k * PAS_MUR)).Clear
        source.Copy Destination:=ws.Cells(2, 2 + k * PAS_MUR)
        ' Pourcentage des ouvertures du mur précédent (H1:I1 de son tableau)
        ws.Range(ws.Cells(1, 8 + (k - 1) * PAS_MUR), ws.Cells(1, 9 + (k - 1) * PAS_MUR)).Copy _
            Destination:=ws.Cells(1, 8 + k * PAS_MUR)
        ' La toiture de la copie dépend de son propre titre (B5 -> P5, AD5, ...)
        colP = Split(ws.Cells(1, 2 + (k - 1) * PAS_MUR).Address(True, True), "$")(1)
        colB = Split(ws.Cells(1, 2 + k * PAS_MUR).Address(True, True), "$")(1)
        ' (Replace agit directement sur les formules ; pas d'argument LookIn ici)
        source.Offset(0, PAS_MUR).Replace What:="$" & colP & "$5", Replacement:="$" & colB & "$5", _
            LookAt:=xlPart, MatchCase:=False
        ' Mêmes largeurs de colonnes que le mur précédent
        For c = 2 To 17
            ws.Columns(c + k * PAS_MUR).ColumnWidth = ws.Columns(c + (k - 1) * PAS_MUR).ColumnWidth
        Next c
        ' type (Mur / Poteau) et numéro du tableau ajouté : attribués par NumeroterTableaux
        ws.Range(ws.Cells(2, 2 + k * PAS_MUR), ws.Cells(2, 3 + k * PAS_MUR)).ClearContents
    Next k

    ' Titres Mur k / Pot k, ou en fondation mixte liste Mur / Poteau et numéro
    NumeroterTableaux ws, nbMurs

    ' Matrice des micropieux : une colonne par mur
    ConstruireMatrice ws
    AfficherEtages ws                        ' lignes et colonnes selon le niveau et le type de fondation

Fin:
    Application.CutCopyMode = False
    Application.EnableEvents = True
    Application.ScreenUpdating = True
End Sub

' Applique le type de fondation (M1) de la feuille active : titres Mur / Pot, copies
' des murs ou poteaux, matrice des micropieux et affichage (macro à lancer à la main si
' le code de la feuille, CodeFeuille.txt, n'est pas installé)
Public Sub AppliquerTypeFondation()
    DupliquerMurs ActiveSheet
End Sub

' Nombre de tableaux de descente de charges : nombre de murs (G1), plus en fondation
' mixte le nombre de poteaux (P1)
Public Function NbTableaux(ws As Worksheet) As Long
    NbTableaux = Val(ws.Range("G1").Value)
    If CStr(ws.Range("M1").Value) = "Mixte" Then NbTableaux = NbTableaux + Val(ws.Range("P1").Value)
    If NbTableaux < 1 Then NbTableaux = 1
End Function

' Type de fondation d'un tableau (dc : décalage de colonnes du tableau) : celui de M1 ;
' fondation mixte : murs (les G1 premiers tableaux) « Semelle filante » (kN/ml), poteaux
' (tableaux suivants) « Semelle isolée » (kN)
Public Function TypeTableau(ws As Worksheet, dc As Long) As String
    TypeTableau = CStr(ws.Range("M1").Value)
    If TypeTableau = "Mixte" Then
        TypeTableau = IIf(dc \ PAS_MUR < Val(ws.Range("G1").Value), "Semelle filante", "Semelle isolée")
    End If
End Function

' Titres des tableaux (ligne 2) : Mur 01, Mur 02... (semelle filante), Pot 01... (semelle
' isolée) ; fondation mixte : murs (nombre G1) puis poteaux (nombre P1). Type de chaque
' tableau en Q2 (masqué), lu par les formules.
Public Sub NumeroterTableaux(ws As Worksheet, Optional n As Long = 0)
    Dim k As Long, nM As Long, typeF As String, ev As Boolean, typeT As String
    ev = Application.EnableEvents
    Application.EnableEvents = False
    If n = 0 Then n = NbTableaux(ws)
    typeF = CStr(ws.Range("M1").Value)
    nM = Val(ws.Range("G1").Value)
    For k = 0 To n - 1
        typeT = TypeTableau(ws, k * PAS_MUR)
        With ws.Cells(2, 2 + k * PAS_MUR)
            .Validation.Delete
            .Interior.Pattern = xlNone
            If typeF = "Mixte" Then
                .Value = IIf(k < nM, "Mur " & Format(k + 1, "00"), "Pot " & Format(k - nM + 1, "00"))
            Else
                .Value = IIf(typeF = "Semelle isolée", "Pot ", "Mur ") & Format(k + 1, "00")
            End If
            .Font.Bold = True
        End With
        ws.Cells(2, 3 + k * PAS_MUR).ClearContents
        With ws.Cells(2, 17 + k * PAS_MUR)      ' type du tableau
            .Formula = "=IF($M$1=""Mixte"",""" & typeT & """,$M$1)"
            .NumberFormat = ";;;"
        End With
    Next k
    Application.EnableEvents = ev
End Sub
