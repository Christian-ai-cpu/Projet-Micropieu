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

Private Const COUL_SAISIE_DM As Long = 8964355   ' vert émeraude (saisie)
Public Const PAS_MUR As Long = 17          ' 16 colonnes (B à Q) + 1 colonne vide

Public Sub DupliquerMurs(Optional ws As Worksheet)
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
        If Left(t, 4) <> "Mur " And Left(t, 4) <> "Pot " And t <> "Mur" And t <> "Poteau" Then Exit Do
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
' en fondation mixte, tableau « Poteau » (liste de la ligne 2) : « Semelle isolée »
' (charges en kN)
Public Function TypeTableau(ws As Worksheet, dc As Long) As String
    TypeTableau = CStr(ws.Range("M1").Value)
    If TypeTableau = "Mixte" And CStr(ws.Cells(2, 2 + dc).Value) = "Poteau" Then TypeTableau = "Semelle isolée"
End Function

' Titres des tableaux (ligne 2) : semelle filante « Mur k », semelle isolée « Pot k » ;
' fondation mixte : liste Mur / Poteau (colonne B du tableau) et numéro dans l'ordre
' (colonne C) : Mur 01, Mur 02, Poteau 01... ; tableaux sans type : murs d'abord (nombre
' G1), puis poteaux. Type effectif du tableau en Q2 (masqué), lu par les formules.
Public Sub NumeroterTableaux(ws As Worksheet, Optional n As Long = 0)
    Dim k As Long, t As String, nM As Long, cM As Long, cP As Long, mixte As Boolean, ev As Boolean
    ev = Application.EnableEvents
    Application.EnableEvents = False
    If n = 0 Then n = NbTableaux(ws)
    mixte = (CStr(ws.Range("M1").Value) = "Mixte")
    nM = Val(ws.Range("G1").Value)
    If mixte Then                            ' murs déjà choisis
        For k = 0 To n - 1
            If CStr(ws.Cells(2, 2 + k * PAS_MUR).Value) = "Mur" Then cM = cM + 1
        Next k
    End If
    For k = 0 To n - 1
        With ws.Cells(2, 2 + k * PAS_MUR)
            If mixte Then
                t = CStr(.Value)
                If t <> "Mur" And t <> "Poteau" Then
                    t = IIf(cM < nM, "Mur", "Poteau")
                    If t = "Mur" Then cM = cM + 1
                End If
                .Validation.Delete
                .Validation.Add xlValidateList, xlValidAlertStop, xlBetween, "Mur,Poteau"
                .Value = t
                .Interior.Color = COUL_SAISIE_DM
            Else
                .Validation.Delete
                .Interior.Pattern = xlNone
                .Value = IIf(CStr(ws.Range("M1").Value) = "Semelle isolée", "Pot ", "Mur ") & k + 1
                ws.Cells(2, 3 + k * PAS_MUR).ClearContents
            End If
            .Font.Bold = True
        End With
        ' type effectif du tableau (formules : charges en kN pour un tableau « Poteau »)
        With ws.Cells(2, 17 + k * PAS_MUR)
            .Formula = "=IF($M$1=""Mixte"",IF(" & ws.Cells(2, 2 + k * PAS_MUR).Address(False, False) & _
                "=""Poteau"",""Semelle isolée"",""Mixte""),$M$1)"
            .NumberFormat = ";;;"
        End With
    Next k
    ' numéros dans l'ordre logique, par type
    If mixte Then
        cM = 0: cP = 0
        For k = 0 To n - 1
            If CStr(ws.Cells(2, 2 + k * PAS_MUR).Value) = "Mur" Then
                cM = cM + 1: ws.Cells(2, 3 + k * PAS_MUR).Value = "'" & Format(cM, "00")
            Else
                cP = cP + 1: ws.Cells(2, 3 + k * PAS_MUR).Value = "'" & Format(cP, "00")
            End If
            ws.Cells(2, 3 + k * PAS_MUR).Font.Bold = True
        Next k
    End If
    Application.EnableEvents = ev
End Sub
