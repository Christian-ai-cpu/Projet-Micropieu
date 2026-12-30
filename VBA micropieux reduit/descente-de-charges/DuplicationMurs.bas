Attribute VB_Name = "DuplicationMurs"
Option Explicit
Public Const PAS_MUR As Long = 17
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
    nbMurs = NbTableaux(ws)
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
        Set source = ws.Range(ws.Cells(2, 2 + (k - 1) * PAS_MUR), ws.Cells(derniere, 17 + (k - 1) * PAS_MUR))
        ws.Range(ws.Cells(1, 2 + k * PAS_MUR - 1), ws.Cells(derniere, 17 + k * PAS_MUR)).Clear
        source.Copy Destination:=ws.Cells(2, 2 + k * PAS_MUR)
        ws.Range(ws.Cells(1, 8 + (k - 1) * PAS_MUR), ws.Cells(1, 9 + (k - 1) * PAS_MUR)).Copy Destination:=ws.Cells(1, 8 + k * PAS_MUR)
        colP = Split(ws.Cells(1, 2 + (k - 1) * PAS_MUR).Address(True, True), "$")(1)
        colB = Split(ws.Cells(1, 2 + k * PAS_MUR).Address(True, True), "$")(1)
        source.Offset(0, PAS_MUR).Replace What:="$" & colP & "$5", Replacement:="$" & colB & "$5", LookAt:=xlPart, MatchCase:=False
        For c = 2 To 17
            ws.Columns(c + k * PAS_MUR).ColumnWidth = ws.Columns(c + (k - 1) * PAS_MUR).ColumnWidth
        Next c
        ws.Range(ws.Cells(2, 2 + k * PAS_MUR), ws.Cells(2, 3 + k * PAS_MUR)).ClearContents
    Next k
    NumeroterTableaux ws, nbMurs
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
Public Function NbTableaux(ws As Worksheet) As Long
    NbTableaux = Val(ws.Range("G1").Value)
    If CStr(ws.Range("M1").Value) = "Mixte" Then NbTableaux = NbTableaux + Val(ws.Range("P1").Value)
    If NbTableaux < 1 Then NbTableaux = 1
End Function
Public Function TypeTableau(ws As Worksheet, dc As Long) As String
    TypeTableau = CStr(ws.Range("M1").Value)
    If TypeTableau = "Mixte" Then
        TypeTableau = IIf(dc \ PAS_MUR < Val(ws.Range("G1").Value), "Semelle filante", "Semelle isolée")
    End If
End Function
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
        With ws.Cells(2, 17 + k * PAS_MUR)
            .Formula = "=IF($M$1=""Mixte"",""" & typeT & """,$M$1)"
            .NumberFormat = ";;;"
        End With
    Next k
    Application.EnableEvents = ev
End Sub
