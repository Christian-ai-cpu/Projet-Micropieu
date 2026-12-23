Attribute VB_Name = "DuplicationMurs"
Option Explicit
Private Const COUL_SAISIE_DM As Long = 8964355
Public Const PAS_MUR As Long = 17
Public Sub DupliquerMurs(Optional ws As Worksheet)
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
        If Left(t, 4) <> "Mur " And Left(t, 4) <> "Pot " And t <> "Mur" And t <> "Poteau" Then Exit Do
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
    If TypeTableau = "Mixte" And CStr(ws.Cells(2, 2 + dc).Value) = "Poteau" Then TypeTableau = "Semelle isolée"
End Function
Public Sub NumeroterTableaux(ws As Worksheet, Optional n As Long = 0)
    Dim k As Long, t As String, nM As Long, cM As Long, cP As Long, mixte As Boolean, ev As Boolean
    ev = Application.EnableEvents
    Application.EnableEvents = False
    If n = 0 Then n = NbTableaux(ws)
    mixte = (CStr(ws.Range("M1").Value) = "Mixte")
    nM = Val(ws.Range("G1").Value)
    If mixte Then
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
        With ws.Cells(2, 17 + k * PAS_MUR)
            .Formula = "=IF($M$1=""Mixte"",IF(" & ws.Cells(2, 2 + k * PAS_MUR).Address(False, False) & "=""Poteau"",""Semelle isolée"",""Mixte""),$M$1)"
            .NumberFormat = ";;;"
        End With
    Next k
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
