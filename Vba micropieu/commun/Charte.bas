Attribute VB_Name = "Charte"
Option Explicit
Private mNiveauCalcul As Long, mModeCalcul As Long   ' calcul suspendu (SuspendreCalcul)

' Module « Charte graphique GEOSKILLS ENGINEERING » : les 4 couleurs de la charte et la
' mise en forme commune des feuilles.
' Palette (charte graphique, § 2) :
'   Bleu Nuit      #13005A  RGB(19, 0, 90)     couleur primaire (titres principaux, fonds
'                                               sombres, en-têtes de la descente de charges)
'   Bleu Foncé     #00337C  RGB(0, 51, 124)    couleur secondaire (titres des tableaux)
'   Bleu Océan     #1C82AD  RGB(28, 130, 173)  couleur tertiaire (en-têtes de colonnes)
'   Vert Émeraude  #03C988  RGB(3, 201, 136)   accentuation (cellules à saisir)
'   Blanc          #FFFFFF                     fond principal (valeurs calculées)
' Texte blanc sur les fonds bleus, police CheGuevara Text Sans de taille 10.
'   AppliquerCharte ws, colFin : titres de la feuille (gras, taille 12 et plus, bleu nuit
'     ou vert, seuls sur leur ligne en colonne A ou B, sans fond) remplis jusqu'à la
'     colonne colFin (titres principaux en Bleu Nuit, titres de tableaux en Bleu Foncé),
'     texte blanc sur tous les fonds bleus, police de taille 10 (titres principaux 12).
' Appelé à la fin de la création de chaque feuille (Application.Run « AppliquerCharte »).

Public Const CH_BLEU_NUIT As Long = 5898259        ' RGB(19, 0, 90)
Public Const CH_BLEU_FONCE As Long = 8139520       ' RGB(0, 51, 124)
Public Const CH_BLEU_OCEAN As Long = 11371036      ' RGB(28, 130, 173)
Public Const CH_VERT As Long = 8964355             ' RGB(3, 201, 136)
Public Const CH_BLANC As Long = 16777215           ' RGB(255, 255, 255)
Private Const ANCIEN_VERT As Long = 6919680        ' RGB(0, 150, 105) : titres secondaires (police)

Public Sub AppliquerCharte(ws As Worksheet, Optional colFin As Long = 0)
    Dim fr As Range, r As Long, k As Long, c As Range, principal As Boolean, titre As Boolean
    Dim principaux As String, v As Variant, fin As Long
    On Error Resume Next
    Application.ScreenUpdating = False
    ' Dernière colonne des tableaux (à défaut de colFin) : dernière colonne remplie,
    ' limitée à 30
    fin = colFin
    If fin <= 0 Then
        Set fr = ws.Cells.Find("*", LookIn:=xlFormulas, SearchOrder:=xlByColumns, SearchDirection:=xlPrevious)
        If Not fr Is Nothing Then fin = fr.Column
        If fin > 30 Then fin = 30
        If fin < 5 Then fin = 5
    End If
    ' Titres : remplis sur toute la largeur du tableau
    Set fr = ws.Cells.Find("*", LookIn:=xlFormulas, SearchOrder:=xlByRows, SearchDirection:=xlPrevious)
    If Not fr Is Nothing Then
        For r = 1 To fr.Row
            titre = False
            For k = 1 To 2
                Set c = ws.Cells(r, k)
                If Not titre And Not IsEmpty(c.Value) Then
                    If c.MergeArea.Cells(1, 1).Address = c.Address And c.Font.Bold = True And _
                        c.Font.Size >= 12 And c.Interior.ColorIndex = xlNone And _
                        (c.Font.Color = CH_BLEU_NUIT Or c.Font.Color = ANCIEN_VERT Or c.Font.Color = CH_VERT) Then
                        If Application.WorksheetFunction.CountA(ws.Rows(r)) = 1 Then
                            titre = True
                            principal = (c.Font.Color = CH_BLEU_NUIT)
                            With ws.Range(c, ws.Cells(r, Application.WorksheetFunction.Max(fin, c.MergeArea.Column + _
                                    c.MergeArea.Columns.Count - 1)))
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
    ' Police de la charte, taille 10 ; titres principaux en 12
    ws.Cells.Font.Name = "CheGuevara Text Sans"
    ws.Cells.Font.Size = 10
    For Each v In Split(Mid(principaux, 2), "|")
        If v <> "" Then ws.Rows(CLng(v)).Font.Size = 12
    Next v
    ' Texte blanc sur les fonds bleus (titres, en-têtes)
    PoliceBlanche ws, CH_BLEU_NUIT
    PoliceBlanche ws, CH_BLEU_FONCE
    PoliceBlanche ws, CH_BLEU_OCEAN
    Application.FindFormat.Clear
    MasquerQuadrillage ws                    ' zones sans données en blanc
    On Error GoTo 0
End Sub

' Texte blanc dans les cellules remplies de la couleur coul (recherche par format)
Private Sub PoliceBlanche(ws As Worksheet, coul As Long)
    Dim f As Range, premier As String, n As Long
    Application.FindFormat.Clear
    Application.FindFormat.Interior.Color = coul
    Set f = ws.Cells.Find(What:="*", After:=ws.Cells(ws.Rows.Count, ws.Columns.Count), LookIn:=xlFormulas, _
        LookAt:=xlPart, SearchOrder:=xlByRows, SearchDirection:=xlNext, MatchCase:=False, SearchFormat:=True)
    If f Is Nothing Then Exit Sub
    premier = f.Address
    Do
        f.Font.Color = CH_BLANC
        Set f = ws.Cells.Find(What:="*", After:=f, LookIn:=xlFormulas, LookAt:=xlPart, SearchOrder:=xlByRows, _
            SearchDirection:=xlNext, MatchCase:=False, SearchFormat:=True)
        n = n + 1
        If f Is Nothing Or n > 20000 Then Exit Do
    Loop While f.Address <> premier
End Sub

' Unités de la colonne E reportées dans le format des valeurs de la colonne D (format
' personnalisé, ex. 0.00" m"), lignes r1 à r2 ; la colonne E est vidée. Ignorés : unité
' calculée (formule en E, ex. m + référentiel altimétrique), texte fixe en D (en-têtes,
' listes de choix)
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
                    e.ClearContents                  ' bordures du tableau gardées
                    e.Interior.Pattern = xlNone
                End If
            End If
        End If
    Next r
    On Error GoTo 0
End Sub

' Quadrillage d'Excel masqué : les parties de la feuille sans données apparaissent en
' blanc (fond principal de la charte) ; seules les bordures des tableaux restent
Public Sub MasquerQuadrillage(ws As Worksheet)
    Dim w As Window, actif As Object
    On Error Resume Next
    For Each w In ws.Parent.Windows
        w.SheetViews(ws.Name).DisplayGridlines = False
    Next w
    If Err.Number <> 0 Then                  ' Excel ancien : par la feuille active
        Err.Clear
        Set actif = ActiveSheet
        ws.Activate
        ActiveWindow.DisplayGridlines = False
        actif.Activate
    End If
    On Error GoTo 0
End Sub

' Bordures des cellules non renseignées (vides, sans formule, sans fond) en blanc :
' chaque bord est blanchi seulement si la cellule voisine de ce côté est aussi non
' renseignée (les bordures des cellules renseignées restent visibles) ; la plage sauf
' (tableau à remplir sans fond, ex. données géotechniques) n'est pas touchée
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

' Calcul suspendu pendant les macros qui écrivent beaucoup de formules (un seul recalcul
' à la fin au lieu d'un recalcul après chaque écriture) ; appels imbriqués comptés : le
' mode de calcul d'origine est rétabli au dernier ReprendreCalcul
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
