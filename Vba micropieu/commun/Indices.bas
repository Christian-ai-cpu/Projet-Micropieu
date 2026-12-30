Attribute VB_Name = "Indices"
Option Explicit
' Feuille « Indices » (1re feuille du classeur) : tableau des indices de révision de
' l'outil (révision, date, modifications) :
'   - les évolutions de l'outil sont listées ci-dessous (HistoriqueOutil) : à chaque
'     élément ajouté à l'outil, une ligne « date|modification » y est ajoutée ;
'   - CreerFeuilleIndices / MettreAJourIndices : crée ou met à jour la feuille (indices
'     A, B, C... dans l'ordre de l'historique) ; les lignes ajoutées à la main
'     (AjouterIndice) après l'historique sont conservées ;
'   - AjouterIndice : ajoute un indice à la date du jour, modifications saisies.
' Charte GEOSKILLS : titre Bleu Nuit, en-tête Bleu Foncé, texte blanc, police CheGuevara.

Private Const NOM_FEUILLE As String = "Indices"
Private Const COUL_ENTETE As Long = 8139520        ' RGB(0, 51, 124) : Bleu Foncé (charte)
Private Const COUL_TEXTE As Long = 8139520         ' texte des lignes en Bleu Foncé
Private Const LIGNE_ENTETE As Long = 4

' Évolutions de l'outil (date|modifications), de la plus ancienne à la plus récente
Private Function HistoriqueOutil() As Variant
    HistoriqueOutil = Array( _
        "17/11/2026|Création : vérification structurelle du micropieu (efforts en tête H0, M0) et vérification de l'armature", _
        "23/11/2026|Dimensionnement des platines d'appui (côté, épaisseur) de chaque micropieu", _
        "24/11/2026|Charte graphique GEOSKILLS (couleurs, police) sur les feuilles de calcul", _
        "26/11/2026|Descente de charges : type de fondation (semelle filante, isolée, mixte) et charges d'exploitation par plancher", _
        "14/12/2026|Calcul Portance : frottement axial (qs, Rs) par couche et graphique de la capacité portante", _
        "18/12/2026|Données du projet et descente de charges : refonte (fondation, couches de sol, semelles du soubassement)", _
        "21/12/2026|Logo officiel ; combinaisons d'actions NF EN 1990 dans les tableaux normatifs", _
        "22/12/2026|Charte appliquée à toutes les feuilles ; feuille « Note de calcul »", _
        "23/12/2026|Descente de charges mixte (murs et poteaux, kN et kN/ml) ; vérification structurelle mise à jour automatiquement", _
        "30/12/2026|Insertion finale du micropieu type II et mise en forme ; descente de charges élémentaire ou combinée ; " & _
            "tableau de définition des micropieux et récapitulatif des quantités ; feuille des indices")
End Function

Public Sub CreerFeuilleIndices()
    MettreAJourIndices
    On Error Resume Next
    ActiveWorkbook.Worksheets(NOM_FEUILLE).Activate
End Sub

' Crée ou met à jour la feuille « Indices » (sans l'activer), placée en 1re position
Public Sub MettreAJourIndices()
    Dim ws As Worksheet, h As Variant, i As Long, r As Long, nH As Long, ajouts As Collection, v As Variant
    Dim actif As Object, ev As Boolean
    On Error Resume Next
    Set actif = ActiveSheet
    Set ws = ActiveWorkbook.Worksheets(NOM_FEUILLE)
    On Error GoTo 0
    ev = Application.EnableEvents
    Application.EnableEvents = False
    If ws Is Nothing Then
        Set ws = ActiveWorkbook.Worksheets.Add(Before:=ActiveWorkbook.Worksheets(1))
        ws.Name = NOM_FEUILLE
    ElseIf ws.Index <> 1 Then
        ws.Move Before:=ActiveWorkbook.Worksheets(1)
    End If
    h = HistoriqueOutil()
    nH = UBound(h) + 1
    ' lignes ajoutées à la main après l'historique : conservées
    Set ajouts = New Collection
    r = LIGNE_ENTETE + 1 + nH
    Do While CStr(ws.Range("B" & r).Value) <> ""
        ajouts.Add Array(ws.Range("C" & r).Value, CStr(ws.Range("D" & r).Value))
        r = r + 1
    Loop
    ws.Cells.Clear
    MettreEnForme ws
    For i = 0 To nH - 1
        EcrireLigne ws, LIGNE_ENTETE + 1 + i, NumIndice(i + 1), DateTexte(CStr(Split(h(i), "|")(0))), CStr(Split(h(i), "|")(1))
    Next i
    r = LIGNE_ENTETE + 1 + nH
    For Each v In ajouts
        EcrireLigne ws, r, NumIndice(r - LIGNE_ENTETE), CDate(v(0)), CStr(v(1))
        r = r + 1
    Next v
    On Error Resume Next
    If Not actif Is Nothing Then actif.Activate
    Application.EnableEvents = ev
End Sub

' Ajoute un indice à la date du jour avec les modifications saisies
Public Sub AjouterIndice()
    Dim ws As Worksheet, r As Long, texte As String
    MettreAJourIndices
    Set ws = ActiveWorkbook.Worksheets(NOM_FEUILLE)
    r = LIGNE_ENTETE
    Do While CStr(ws.Range("B" & r + 1).Value) <> ""
        r = r + 1
    Loop
    texte = InputBox("Modifications de l'indice " & NumIndice(r - LIGNE_ENTETE + 1) & " :", "Nouvel indice de révision")
    If Trim(texte) = "" Then Exit Sub
    EcrireLigne ws, r + 1, NumIndice(r - LIGNE_ENTETE + 1), Date, texte
    ws.Activate
End Sub

' Indice n° n : 1 -> A, 26 -> Z, 27 -> AA...
Private Function NumIndice(ByVal n As Long) As String
    Dim s As String
    Do While n > 0
        s = Chr(65 + (n - 1) Mod 26) & s
        n = (n - 1) \ 26
    Loop
    NumIndice = s
End Function

Private Sub EcrireLigne(ws As Worksheet, r As Long, indice As String, d As Date, texte As String)
    ws.Range("B" & r).Value = indice
    ws.Range("C" & r).Value = d
    ws.Range("D" & r & ":L" & r).Merge
    ws.Range("D" & r).Value = texte
    ws.Range("C" & r).NumberFormat = "dd/mm/yyyy"
    ws.Range("B" & r & ":C" & r).HorizontalAlignment = xlCenter
    ws.Range("B" & r & ":L" & r).VerticalAlignment = xlCenter
    ws.Range("D" & r).HorizontalAlignment = xlLeft
    ws.Range("D" & r).WrapText = True
    If Len(texte) > 95 Then ws.Rows(r).RowHeight = 15 * (1 + Len(texte) \ 95)
    ws.Range("B" & r & ":L" & r).Font.Color = COUL_TEXTE
    With ws.Range("B" & r & ":L" & r).Borders
        .LineStyle = xlContinuous
        .Color = RGB(191, 191, 191)
    End With
    ws.Range("B" & LIGNE_ENTETE & ":L" & r).BorderAround xlContinuous, xlMedium, , COUL_ENTETE
End Sub

Private Sub MettreEnForme(ws As Worksheet)
    ws.Cells.Font.Name = "CheGuevara Text Sans"  ' police de la charte (module Charte)
    ws.Cells.Font.Size = 10
    With ws.Range("B2:L2")
        .Merge
        .Value = "TABLEAU DES INDICES DE RÉVISION DE L'OUTIL"
        .Font.Bold = True
        .Font.Size = 12
        .Font.Color = RGB(255, 255, 255)
        .Interior.Color = 5898259             ' Bleu Nuit (titre principal, charte)
        .HorizontalAlignment = xlCenter
    End With
    ws.Rows(2).RowHeight = 22
    ws.Range("B" & LIGNE_ENTETE & ":D" & LIGNE_ENTETE).Value = Array("RÉVISION", "DATE", "MODIFICATIONS")
    ws.Range("D" & LIGNE_ENTETE & ":L" & LIGNE_ENTETE).Merge
    With ws.Range("B" & LIGNE_ENTETE & ":L" & LIGNE_ENTETE)
        .Font.Bold = True
        .Font.Color = RGB(255, 255, 255)
        .Interior.Color = COUL_ENTETE
        .HorizontalAlignment = xlCenter
        .Borders.LineStyle = xlContinuous
        .Borders.Color = RGB(255, 255, 255)
    End With
    ws.Rows(LIGNE_ENTETE).RowHeight = 20
    ws.Columns("A").ColumnWidth = 3
    ws.Columns("B").ColumnWidth = 12
    ws.Columns("C").ColumnWidth = 14
    ws.Columns("D:L").ColumnWidth = 11
    On Error Resume Next
    Application.Run "MasquerQuadrillage", ws
    On Error GoTo 0
End Sub

' Date « jj/mm/aaaa » de l'historique, indépendante des paramètres régionaux
Private Function DateTexte(t As String) As Date
    Dim p As Variant
    p = Split(t, "/")
    DateTexte = DateSerial(CLng(p(2)), CLng(p(1)), CLng(p(0)))
End Function
