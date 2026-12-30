Attribute VB_Name = "Charte"
Option Explicit
Private mNiveauCalcul As Long, mModeCalcul As Long
Public Const CH_BLEU_NUIT As Long = 5898259
Public Const CH_BLEU_FONCE As Long = 8139520
Public Const CH_BLEU_OCEAN As Long = 11371036
Public Const CH_VERT As Long = 8964355
Public Const CH_BLANC As Long = 16777215
Private Const ANCIEN_VERT As Long = 6919680
Public Sub AppliquerCharte(ws As Worksheet, Optional colFin As Long = 0)
    Dim fr As Range, r As Long, k As Long, c As Range, principal As Boolean, titre As Boolean
    Dim principaux As String, v As Variant, fin As Long
    On Error Resume Next
    Application.ScreenUpdating = False
    fin = colFin
    If fin <= 0 Then
        Set fr = ws.Cells.Find("*", LookIn:=xlFormulas, SearchOrder:=xlByColumns, SearchDirection:=xlPrevious)
        If Not fr Is Nothing Then fin = fr.Column
        If fin > 30 Then fin = 30
        If fin < 5 Then fin = 5
    End If
    Set fr = ws.Cells.Find("*", LookIn:=xlFormulas, SearchOrder:=xlByRows, SearchDirection:=xlPrevious)
    If Not fr Is Nothing Then
        For r = 1 To fr.Row
            titre = False
            For k = 1 To 2
                Set c = ws.Cells(r, k)
                If Not titre And Not IsEmpty(c.Value) Then
                    If c.MergeArea.Cells(1, 1).Address = c.Address And c.Font.Bold = True And c.Font.Size >= 12 And c.Interior.ColorIndex = xlNone And (c.Font.Color = CH_BLEU_NUIT Or c.Font.Color = ANCIEN_VERT Or c.Font.Color = CH_VERT) Then
                        If Application.WorksheetFunction.CountA(ws.Rows(r)) = 1 Then
                            titre = True
                            principal = (c.Font.Color = CH_BLEU_NUIT)
                            With ws.Range(c, ws.Cells(r, Application.WorksheetFunction.Max(fin, c.MergeArea.Column + c.MergeArea.Columns.Count - 1)))
                                .Interior.Color = IIf(principal, CH_BLEU_NUIT, CH_BLEU_FONCE)
                                .Font.Color = CH_BLANC
                                .Font.Underline = xlUnderlineStyleNone
                                .Font.Bold = True
                            End With
                            If principal Then principaux = principaux & "|" & r
                        End If
                    End If
                End If
            Next k
        Next r
    End If
    ws.Cells.Font.Name = "CheGuevara Text Sans"
    ws.Cells.Font.Size = 10
    For Each v In Split(Mid(principaux, 2), "|")
        If v <> "" Then ws.Rows(CLng(v)).Font.Size = 12
    Next v
    PoliceBlanche ws, CH_BLEU_NUIT
    PoliceBlanche ws, CH_BLEU_FONCE
    PoliceBlanche ws, CH_BLEU_OCEAN
    Application.FindFormat.Clear
    MasquerQuadrillage ws
    On Error GoTo 0
End Sub
Private Sub PoliceBlanche(ws As Worksheet, coul As Long)
    Dim f As Range, premier As String, n As Long
    Application.FindFormat.Clear
    Application.FindFormat.Interior.Color = coul
    Set f = ws.Cells.Find(What:="*", After:=ws.Cells(ws.Rows.Count, ws.Columns.Count), LookIn:=xlFormulas, LookAt:=xlPart, SearchOrder:=xlByRows, SearchDirection:=xlNext, MatchCase:=False, SearchFormat:=True)
    If f Is Nothing Then Exit Sub
    premier = f.Address
    Do
        f.Font.Color = CH_BLANC
        Set f = ws.Cells.Find(What:="*", After:=f, LookIn:=xlFormulas, LookAt:=xlPart, SearchOrder:=xlByRows, SearchDirection:=xlNext, MatchCase:=False, SearchFormat:=True)
        n = n + 1
        If f Is Nothing Or n > 20000 Then Exit Do
    Loop While f.Address <> premier
End Sub
Public Sub UnitesDansValeurs(ws As Worksheet, r1 As Long, r2 As Long)
    Dim r As Long, u As String, d As Range, e As Range, fmt As String
    On Error Resume Next
    For r = r1 To r2
        Set d = ws.Range("D" & r)
        Set e = ws.Range("E" & r)
        u = Trim(CStr(e.Value))
        If u <> "" And Not e.HasFormula And e.MergeCells = False And d.MergeCells = False Then
            If d.HasFormula Or IsEmpty(d.Value) Or (IsNumeric(d.Value) And VarType(d.Value) <> vbString) Then
                fmt = d.NumberFormat
                If fmt <> "@" Then
                    If fmt = "" Then fmt = "General"
                    d.NumberFormat = fmt & " """ & Replace(u, """", "") & """"
                    e.ClearContents
                    e.Interior.Pattern = xlNone
                End If
            End If
        End If
    Next r
    On Error GoTo 0
End Sub
Public Sub MasquerQuadrillage(ws As Worksheet)
    Dim w As Window, actif As Object
    On Error Resume Next
    For Each w In ws.Parent.Windows
        w.SheetViews(ws.Name).DisplayGridlines = False
    Next w
    If Err.Number <> 0 Then
        Err.Clear
        Set actif = ActiveSheet
        ws.Activate
        ActiveWindow.DisplayGridlines = False
        actif.Activate
    End If
    On Error GoTo 0
End Sub
Public Sub BorduresVidesBlanches(ws As Worksheet, Optional sauf As Range)
    Dim c As Range, r As Long, k As Long, voisins As Variant, bords As Variant, i As Long
    Dim dr As Long, dc As Long
    On Error Resume Next
    Application.ScreenUpdating = False
    bords = Array(xlEdgeTop, xlEdgeBottom, xlEdgeLeft, xlEdgeRight)
    For Each c In ws.UsedRange.Cells
        If Not sauf Is Nothing Then
            If Not Intersect(c, sauf) Is Nothing Then GoTo Suivante
        End If
        If NonRenseignee(c) Then
            For i = 0 To 3
                dr = Choose(i + 1, -1, 1, 0, 0): dc = Choose(i + 1, 0, 0, -1, 1)
                If c.Row + dr >= 1 And c.Column + dc >= 1 Then
                    If NonRenseignee(c.Offset(dr, dc)) Then
                        If c.Borders(bords(i)).LineStyle <> xlNone Then c.Borders(bords(i)).Color = CH_BLANC
                    End If
                End If
            Next i
        End If
Suivante:
    Next c
    On Error GoTo 0
End Sub
Private Function NonRenseignee(c As Range) As Boolean
    Dim m As Range
    Set m = c.MergeArea.Cells(1, 1)
    NonRenseignee = (IsEmpty(m.Value) And Not m.HasFormula And m.Interior.Pattern = xlNone)
End Function
Public Sub SuspendreCalcul()
    On Error Resume Next
    If mNiveauCalcul = 0 Then
        mModeCalcul = Application.Calculation
        Application.Calculation = xlCalculationManual
    End If
    mNiveauCalcul = mNiveauCalcul + 1
End Sub
Public Sub ReprendreCalcul(Optional forcer As Boolean = False)
    On Error Resume Next
    If forcer Then mNiveauCalcul = 0 Else If mNiveauCalcul > 0 Then mNiveauCalcul = mNiveauCalcul - 1
    If mNiveauCalcul = 0 And mModeCalcul <> 0 Then
        Application.Calculation = mModeCalcul
        mModeCalcul = 0
    End If
End Sub
