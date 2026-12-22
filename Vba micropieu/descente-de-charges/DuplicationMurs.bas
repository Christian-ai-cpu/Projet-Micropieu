Attribute VB_Name = "DuplicationMurs"
Option Explicit

' Module « Duplication des murs » : le nombre de murs se saisit en G1
' (« Entrez le nombre de murs », créé par la macro du tableau).
' Les murs déjà présents sont conservés avec toutes leurs saisies ; chaque mur ajouté
' est une copie du mur juste avant lui (tableau de la ligne 2 jusqu'au récapitulatif
' G / Q, et pourcentage des ouvertures H1:I1 de ce mur), placée à droite avec une
' colonne vide entre deux tableaux (pas de PAS_MUR colonnes) :
'   mur 1 : B à N (tableau d'origine), mur 2 : P à AB, mur 3 : AD à AP, ...
' Nombre diminué : les derniers murs sont supprimés. Le titre « Mur k » (ou « Pot k »
' en semelle isolée) est écrit en ligne 2 au-dessus de chaque tableau.
' Niveau d'étage (C1) et catégorie (E1) restent communs à tous les murs.
' Appelé automatiquement quand G1 change (voir CodeFeuille.txt), ou à la main.
' À lancer après RemplirChargePermanente et RemplirChargeExploitation.

Public Const PAS_MUR As Long = 16          ' 15 colonnes (B à P) + 1 colonne vide

Public Sub DupliquerMurs(Optional ws As Worksheet)
    Dim nbMurs As Long, nbAvant As Long, k As Long, derniere As Long, c As Long
    Dim source As Range, colB As String, colP As String, nom As String, t As String

    If ws Is Nothing Then Set ws = ActiveSheet
    nbMurs = Val(ws.Range("G1").Value)
    If nbMurs < 1 Then nbMurs = 1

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
        Set source = ws.Range(ws.Cells(2, 2 + (k - 1) * PAS_MUR), ws.Cells(derniere, 16 + (k - 1) * PAS_MUR))
        ws.Range(ws.Cells(1, 2 + k * PAS_MUR - 1), ws.Cells(derniere, 16 + k * PAS_MUR)).Clear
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
        For c = 2 To 16
            ws.Columns(c + k * PAS_MUR).ColumnWidth = ws.Columns(c + (k - 1) * PAS_MUR).ColumnWidth
        Next c
    Next k

    ' Titres Mur k / Pot k (type de fondation éventuellement changé)
    For k = 0 To nbMurs - 1
        ws.Cells(2, 2 + k * PAS_MUR).Value = nom & k + 1
        ws.Cells(2, 2 + k * PAS_MUR).Font.Bold = True
    Next k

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
