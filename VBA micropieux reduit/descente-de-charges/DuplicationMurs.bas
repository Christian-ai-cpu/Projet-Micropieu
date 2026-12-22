Attribute VB_Name = "DuplicationMurs"
Option Explicit
Public Const PAS_MUR As Long = 16
Public Sub DupliquerMurs(Optional ws As Worksheet)
    Dim nbMurs As Long, nbAvant As Long, k As Long, derniere As Long, c As Long
    Dim source As Range, colB As String, colP As String, nom As String, t As String
    If ws Is Nothing Then Set ws = ActiveSheet
    nbMurs = Val(ws.Range("G1").Value)
    If nbMurs < 1 Then nbMurs = 1
    Application.ScreenUpdating = False
    Application.EnableEvents = False
    On Error GoTo Fin
    nbAvant = 1
    Do
        t = CStr(ws.Cells(2, 2 + nbAvant * PAS_MUR).Value)
        If Left(t, 4) <> "Mur " And Left(t, 4) <> "Pot " Then Exit Do
        nbAvant = nbAvant + 1
    Loop While nbAvant < 200
    derniere = ws.Cells(LigneMatrice(ws) - 1, "B").End(xlUp).Row
    nom = IIf(CStr(ws.Range("M1").Value) = "Semelle isolée", "Pot ", "Mur ")
    If nbAvant > nbMurs Then
        ws.Range(ws.Cells(1, 2 + nbMurs * PAS_MUR - 1), ws.Cells(LigneMatrice(ws) - 1, ws.Columns.Count)).Clear
        nbAvant = nbMurs
    End If
    For k = nbAvant To nbMurs - 1
        Set source = ws.Range(ws.Cells(2, 2 + (k - 1) * PAS_MUR), ws.Cells(derniere, 16 + (k - 1) * PAS_MUR))
        ws.Range(ws.Cells(1, 2 + k * PAS_MUR - 1), ws.Cells(derniere, 16 + k * PAS_MUR)).Clear
        source.Copy Destination:=ws.Cells(2, 2 + k * PAS_MUR)
        ws.Range(ws.Cells(1, 8 + (k - 1) * PAS_MUR), ws.Cells(1, 9 + (k - 1) * PAS_MUR)).Copy Destination:=ws.Cells(1, 8 + k * PAS_MUR)
        colP = Split(ws.Cells(1, 2 + (k - 1) * PAS_MUR).Address(True, True), "$")(1)
        colB = Split(ws.Cells(1, 2 + k * PAS_MUR).Address(True, True), "$")(1)
        source.Offset(0, PAS_MUR).Replace What:="$" & colP & "$5", Replacement:="$" & colB & "$5", LookAt:=xlPart, MatchCase:=False
        For c = 2 To 16
            ws.Columns(c + k * PAS_MUR).ColumnWidth = ws.Columns(c + (k - 1) * PAS_MUR).ColumnWidth
        Next c
    Next k
    For k = 0 To nbMurs - 1
        ws.Cells(2, 2 + k * PAS_MUR).Value = nom & k + 1
        ws.Cells(2, 2 + k * PAS_MUR).Font.Bold = True
    Next k
    ConstruireMatrice ws
    AfficherEtages ws
Fin:
    Application.CutCopyMode = False
    Application.EnableEvents = True
    Application.ScreenUpdating = True
End Sub
Public Sub AppliquerTypeFondation()
    DupliquerMurs ActiveSheet
End Sub
