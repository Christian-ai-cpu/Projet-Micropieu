Attribute VB_Name = "Indices"
Option Explicit
' Feuille « Indices » : tableau des indices de révision du classeur (révision, date,
' modifications), complété au fil des versions :
'   - CreerFeuilleIndices : crée la feuille (1re ligne : indice A, date du jour, Création),
'     ou remet en forme celle qui existe en gardant ses lignes ;
'   - AjouterIndice : ajoute la ligne suivante (B, C, ... Z, AA, AB...), date du jour,
'     modifications saisies dans une boîte de dialogue.
' Charte GEOSKILLS : en-tête Bleu Foncé, texte blanc, police de la charte (module Charte).

Private Const NOM_FEUILLE As String = "Indices"
Private Const COUL_ENTETE As Long = 8139520        ' RGB(0, 51, 124) : Bleu Foncé (charte)
Private Const COUL_TEXTE As Long = 8139520         ' texte des lignes en Bleu Foncé
Private Const LIGNE_ENTETE As Long = 4

Public Sub CreerFeuilleIndices()
    Dim ws As Worksheet
    On Error Resume Next
    Set ws = ActiveWorkbook.Worksheets(NOM_FEUILLE)
    On Error GoTo 0
    If ws Is Nothing Then
        Set ws = ActiveWorkbook.Worksheets.Add(After:=ActiveWorkbook.Worksheets(ActiveWorkbook.Worksheets.Count))
        ws.Name = NOM_FEUILLE
    End If
    MettreEnForme ws
    If DerniereLigne(ws) = LIGNE_ENTETE Then EcrireLigne ws, LIGNE_ENTETE + 1, "A", Date, "Création"
    ws.Activate
End Sub

' Ajoute l'indice suivant (date du jour) avec les modifications saisies
Public Sub AjouterIndice()
    Dim ws As Worksheet, r As Long, texte As String, indice As String
    On Error Resume Next
    Set ws = ActiveWorkbook.Worksheets(NOM_FEUILLE)
    On Error GoTo 0
    If ws Is Nothing Then
        CreerFeuilleIndices
        Set ws = ActiveWorkbook.Worksheets(NOM_FEUILLE)
    End If
    r = DerniereLigne(ws)
    indice = IndiceSuivant(CStr(ws.Range("B" & r).Value))
    texte = InputBox("Modifications de l'indice " & indice & " :", "Nouvel indice de révision")
    If Trim(texte) = "" Then Exit Sub
    EcrireLigne ws, r + 1, indice, Date, texte
    ws.Activate
End Sub

' Dernière ligne remplie du tableau (ligne d'en-tête s'il est vide)
Private Function DerniereLigne(ws As Worksheet) As Long
    DerniereLigne = LIGNE_ENTETE
    Do While CStr(ws.Range("B" & DerniereLigne + 1).Value) <> ""
        DerniereLigne = DerniereLigne + 1
    Loop
End Function

' Indice suivant : "" -> A, A -> B, ..., Z -> AA, AZ -> BA...
Private Function IndiceSuivant(ind As String) As String
    Dim i As Long, c As String, res As String, retenue As Boolean
    ind = UCase(Trim(ind))
    If ind = "" Then IndiceSuivant = "A": Exit Function
    res = ind: retenue = True
    For i = Len(ind) To 1 Step -1
        If Not retenue Then Exit For
        c = Mid(ind, i, 1)
        If c = "Z" Then
            Mid(res, i, 1) = "A"
        Else
            Mid(res, i, 1) = Chr(Asc(c) + 1)
            retenue = False
        End If
    Next i
    If retenue Then res = "A" & res
    IndiceSuivant = res
End Function

Private Sub EcrireLigne(ws As Worksheet, r As Long, indice As String, d As Date, texte As String)
    ws.Range("B" & r).Value = indice
    ws.Range("C" & r).Value = d
    ws.Range("D" & r & ":J" & r).Merge
    ws.Range("D" & r).Value = texte
    ws.Range("C" & r).NumberFormat = "dd/mm/yyyy"
    ws.Range("B" & r & ":C" & r).HorizontalAlignment = xlCenter
    ws.Range("D" & r).HorizontalAlignment = xlLeft
    ws.Range("D" & r).WrapText = True
    ws.Range("B" & r & ":J" & r).Font.Color = COUL_TEXTE
    With ws.Range("B" & r & ":J" & r).Borders
        .LineStyle = xlContinuous
        .Color = RGB(191, 191, 191)
    End With
    ws.Range("B" & LIGNE_ENTETE & ":J" & r).BorderAround xlContinuous, xlMedium, , COUL_ENTETE
End Sub

Private Sub MettreEnForme(ws As Worksheet)
    With ws.Range("B2:J2")
        .UnMerge
        .Merge
        .Value = "TABLEAU DES INDICES DE RÉVISION"
        .Font.Bold = True
        .Font.Size = 12
        .Font.Color = RGB(255, 255, 255)
        .Interior.Color = 5898259             ' Bleu Nuit (titre principal, charte)
        .HorizontalAlignment = xlCenter
    End With
    ws.Range("B" & LIGNE_ENTETE & ":D" & LIGNE_ENTETE).Value = Array("RÉVISION", "DATE", "MODIFICATIONS")
    ws.Range("D" & LIGNE_ENTETE & ":J" & LIGNE_ENTETE).Merge
    With ws.Range("B" & LIGNE_ENTETE & ":J" & LIGNE_ENTETE)
        .Font.Bold = True
        .Font.Color = RGB(255, 255, 255)
        .Interior.Color = COUL_ENTETE
        .HorizontalAlignment = xlCenter
        .Borders.LineStyle = xlContinuous
        .Borders.Color = RGB(255, 255, 255)
    End With
    ws.Columns("A").ColumnWidth = 3
    ws.Columns("B").ColumnWidth = 12
    ws.Columns("C").ColumnWidth = 14
    ws.Columns("D:J").ColumnWidth = 12
    On Error Resume Next
    ws.Cells.Font.Name = "CheGuevara Text Sans"  ' police de la charte (module Charte)
    ws.Cells.Font.Size = 10
    ws.Range("B2").Font.Size = 12
    Application.Run "MasquerQuadrillage", ws
    On Error GoTo 0
End Sub
