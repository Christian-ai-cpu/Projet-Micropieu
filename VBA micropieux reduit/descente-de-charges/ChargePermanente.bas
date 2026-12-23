Attribute VB_Name = "ChargePermanente"
Option Explicit
Private enRemplissage As Boolean
Private Const COUL_SAISIE As Long = 8964355
Private Const COUL_CALCUL As Long = 16777215
Private Const TYPES_TOITURE As String = "Toiture fermettes industrielles + tuiles," & "Toiture fermettes industrielles + ardoises,Toiture charpente traditionnelle bois massif"
Public Const LIGNE_POIDS_TOITURE As String = "Poids surfacique de la toiture"
Private Const PENTES As String = "18,20,25,30,45"
Private Const PLANCHERS As String = "Plancher dalle pleine 10 cm,Plancher dalle pleine 12 cm,Plancher dalle pleine 13 cm,Plancher dalle pleine 15 cm,Plancher dalle pleine 16 cm,Plancher dalle pleine 18 cm,Plancher dalle pleine 20 cm,Plancher dalle pleine 22 cm,Plancher dalle pleine 24 cm,Plancher dalle pleine 25 cm,Plancher dalle pleine 30 cm," & "Plancher poutrelles hourdis 12+5,Plancher poutrelles hourdis 13+4,Plancher poutrelles hourdis 16+4,Plancher poutrelles hourdis 20+5,Plancher bois traditionnel"
Private Const POUTRES As String = "Poutre BA,Poutre bois,Poutre métallique,Non"
Private Const POTEAUX As String = "Poteau BA,Poteau bois,Poteau métallique,Non"
Private Const SEMELLES As String = "Semelle BA,Semelle filante,Semelle isolée,Semelle béton non armé,Semelle gros béton," & "Semelle maçonnerie de moellons,Non"
Private Const REVETEMENTS As String = "Carrelage grès cérame,Dalles épaisses (marbre),Parquet traditionnel,Sols minces"
Private Const ENDUIT_ISOLANT As Double = 0.2
Private Const SUFFIXE_MUR As String = " end+isol"
Private Const MURS As String = "Agglos creux end+isol 15 cm,Agglos creux end+isol 20 cm," & "Agglos creux end+isol 22 cm,Agglos pleins end+isol 15 cm," & "Agglos pleins end+isol 20 cm,Blocs à bancher end+isol 15 cm," & "Blocs à bancher end+isol 20 cm,Blocs à bancher end+isol 25 cm," & "Blocs à bancher end+isol 30 cm,Béton banché end+isol 15 cm," & "Béton banché end+isol 20 cm,Béton banché end+isol 25 cm," & "Béton banché end+isol 30 cm,Briques creuses end+isol 15 cm," & "Briques creuses end+isol 20 cm,Briques creuses end+isol 25 cm," & "Briques Monomur end+isol 30 cm,Briques Monomur end+isol 37 cm," & "Briques pleines end+isol 10 cm,Briques pleines end+isol 22 cm," & "Briques pleines end+isol 33 cm,Pierre de taille end+isol 30 cm," & "Pierre de taille end+isol 40 cm,Pierre de taille end+isol 50 cm," & "Pierre de taille end+isol 60 cm"
Private Const MURS_SOUB As String = "Agglos creux 15 cm,Agglos creux 20 cm,Agglos creux 22 cm,Agglos pleins 15 cm," & "Agglos pleins 20 cm,Blocs à bancher 15 cm,Blocs à bancher 20 cm," & "Blocs à bancher 25 cm,Blocs à bancher 30 cm,Béton banché 15 cm," & "Béton banché 20 cm,Béton banché 25 cm,Béton banché 30 cm,Briques creuses 15 cm," & "Briques creuses 20 cm,Briques creuses 25 cm,Briques Monomur 30 cm," & "Briques Monomur 37 cm,Briques pleines 10 cm,Briques pleines 22 cm," & "Briques pleines 33 cm,Pierre de taille 30 cm,Pierre de taille 40 cm," & "Pierre de taille 50 cm,Pierre de taille 60 cm"
Public Function NiveauxEtage() As String
    Dim k As Long, s As String, base As String
    For k = 0 To 5
        base = IIf(k = 0, "RDC", "R+" & k)
        s = s & "," & base & "," & base & "+1SS," & base & "+2SS"
    Next k
    NiveauxEtage = Mid(s, 2)
End Function
Public Sub RemplirChargePermanente()
    Dim listes As Variant, i As Long, e As Long, r As Long, debut As Long
    Dim nomBloc As String, sousTotaux As String, k As Long, rPout As Long, rPot As Long, rSem As Long
    If Trim(CStr(ActiveSheet.Range("H4").Value)) <> "Nombre de poutres / poteaux" Or InStr(1, CStr(ActiveSheet.Range("J3").Value), "G (kN)", vbTextCompare) = 0 Then
        CreerTableauChargesPermanentesComplet
    Else
        CreerLigneNiveau ActiveSheet
    End If
    EntetesCharges ActiveSheet
    k = TrouverLigneMatrice(ActiveSheet)
    If k > LIGNE_MATRICE Then ActiveSheet.Range(ActiveSheet.Rows(5), ActiveSheet.Rows(4 + k - LIGNE_MATRICE)).Delete
    Application.ScreenUpdating = False
    enRemplissage = True
    Application.EnableEvents = False
    r = 5
    For e = 6 To -4 Step -1
        If e = 6 Then
            listes = Array(ListeToitures(), LIGNE_POIDS_TOITURE, REVETEMENTS, PLANCHERS, POUTRES)
            nomBloc = "toiture"
        ElseIf e = 0 Then
            listes = Array("RDC", REVETEMENTS, PLANCHERS, POUTRES, POTEAUX, MURS)
            nomBloc = "RDC"
        ElseIf e = -1 Then
            listes = Array("Sous-sol 1,Vide sanitaire 1", REVETEMENTS, PLANCHERS, POUTRES, POTEAUX, MURS)
            nomBloc = "sous-sol 1"
        ElseIf e = -2 Then
            listes = Array("Sous-sol 2,Vide sanitaire 2", POUTRES, POTEAUX, MURS)
            nomBloc = "sous-sol 2"
        ElseIf e = -3 Then
            listes = Array("Vide sanitaire", POTEAUX, MURS)
            nomBloc = "vide sanitaire"
        ElseIf e = -4 Then
            listes = Array("Soubassement", POTEAUX, SEMELLES, "Semelle isolée," & Replace(SEMELLES, ",Semelle isolée", ""), MURS_SOUB)
            nomBloc = "soubassement"
        Else
            listes = Array("Étage " & e, REVETEMENTS, PLANCHERS, POUTRES, POTEAUX, MURS)
            nomBloc = "étage " & e
        End If
        debut = r
        rPout = 0: rPot = 0: rSem = 0
        For i = 0 To UBound(listes)
            With ActiveSheet.Range("B" & r)
                .Validation.Delete
                If InStr(listes(i), ",") > 0 Then AjouterListe ActiveSheet.Range("B" & r), CStr(listes(i)), "Liste " & Split(listes(i), ",")(0)
                .Value = Split(listes(i), ",")(0)
                .Font.Bold = (i = 0)
                .IndentLevel = IIf(listes(i) = REVETEMENTS, 1, 0)
            End With
            MajLigne ActiveSheet, r
            With ActiveSheet
                If InStr(listes(i), ",") > 0 Then .Range("B" & r).Interior.Color = COUL_SAISIE
                If i > 0 Then
                    .Range("C" & r & ":D" & r & ",I" & r).Interior.Color = COUL_CALCUL
                    .Range("E" & r & ":F" & r).Interior.Color = COUL_SAISIE
                    If listes(i) = POTEAUX Or listes(i) = POUTRES Then
                        .Range("G" & r & ":H" & r).Interior.Color = COUL_SAISIE
                        .Range("J" & r).Interior.Color = COUL_CALCUL
                    ElseIf e = -4 Then
                        .Range("G" & r).Interior.Color = COUL_SAISIE
                    End If
                End If
            End With
            If listes(i) = POUTRES Then rPout = r
            If listes(i) = POTEAUX Then rPot = r
            If listes(i) = SEMELLES And rSem = 0 Then rSem = r
            r = r + 1
        Next i
        ActiveSheet.Range("I" & debut & ":J" & debut).ClearContents
        With ActiveSheet
            .Range("B" & r).Validation.Delete
            .Range("B" & r).Value = "Sous-total " & nomBloc
            If rPout > 0 Or rPot > 0 Then
                .Range("I" & r).Formula = "=IF(AND(Q$2=""Mixte""," & ExprPorteur(rPout, rPot, False) & "),0,SUBTOTAL(109,I" & debut & ":INDEX(I:I,ROW()-1)))"
            Else
                .Range("I" & r).Formula = "=SUBTOTAL(109,I" & debut & ":INDEX(I:I,ROW()-1))"
            End If
            .Range("J" & r).ClearContents
            .Range("B" & r & ":Q" & r).Font.Bold = True
            .Range("B" & r).Font.Italic = True
            .Range("I" & r & ":Q" & r).Interior.Color = COUL_CALCUL
        End With
        sousTotaux = sousTotaux & ",I" & r
        r = r + 1
    Next e
    With ActiveSheet
        .Range("B" & r).Value = "TOTAL (somme des sous-totaux)"
        .Range("I" & r).Formula = "=SUM(" & Mid(sousTotaux, 2) & ")"
        .Range("J" & r).Formula = "=SUBTOTAL(109,J5:INDEX(J:J,ROW()-1))"
        .Range("B" & r & ":Q" & r).Font.Bold = True
        .Range("I" & r & ":Q" & r).Interior.Color = COUL_CALCUL
    End With
    enRemplissage = False
    AfficherEtages ActiveSheet
    With ActiveSheet.Columns("I:J")
        .AutoFit
        If .Columns(1).ColumnWidth < 12 Then .Columns(1).ColumnWidth = 12
        If .Columns(2).ColumnWidth < 12 Then .Columns(2).ColumnWidth = 12
    End With
    Application.EnableEvents = True
    Application.ScreenUpdating = True
End Sub
Public Function EpaisseursMur(typeMur As String) As String
    EpaisseursMur = ""
End Function
Public Function EstMur(nom As String) As Boolean
    EstMur = (NatureMur(nom) <> "" And EpaisseurMur(nom) > 0)
End Function
Public Function NatureMur(nom As String) As String
    Dim t As Variant
    For Each t In Array("Agglos creux", "Agglos pleins", "Blocs à bancher", "Béton banché", "Briques creuses", "Briques Monomur", "Briques pleines", "Pierre de taille")
        If Left(nom, Len(t)) = t Then NatureMur = t: Exit Function
    Next t
End Function
Public Function EpaisseurMur(nom As String) As Double
    Dim k As Long, j As Long, t As String
    k = InStr(1, nom, " cm", vbTextCompare)
    If k = 0 Then Exit Function
    j = k - 1
    Do While j > 0
        If Mid(nom, j, 1) Like "[0-9.,]" Then j = j - 1 Else Exit Do
    Loop
    t = Replace(Mid(nom, j + 1, k - j - 1), ",", ".")
    If t <> "" Then EpaisseurMur = Val(t) / 100
End Function
Public Function ListeToitures() As String
    Dim t As Variant, p As Variant, s As String
    For Each t In Split(TYPES_TOITURE, ",")
        For Each p In Split(PENTES, ",")
            s = s & "," & t & " " & p & "°"
        Next p
    Next t
    ListeToitures = Mid(s, 2) & ",Toiture terrasse"
End Function
Public Function PenteToiture(nomToiture As String) As Double
    PenteToiture = Val(Mid(nomToiture, InStrRev(nomToiture, " ") + 1))
End Function
Public Function ChargeToiture(nomToiture As String) As Double
    Dim typeToiture As String
    typeToiture = nomToiture
    If PenteToiture(nomToiture) > 0 Then typeToiture = Left(nomToiture, InStrRev(nomToiture, " ") - 1)
    Select Case typeToiture
        Case "Toiture fermettes industrielles + tuiles":      ChargeToiture = 0.7
        Case "Toiture fermettes industrielles + ardoises":    ChargeToiture = 0.55
        Case "Toiture charpente traditionnelle bois massif":  ChargeToiture = 1
    End Select
End Function
Public Sub AjouterListe(c As Range, liste As String, nom As String)
    Dim wl As Worksheet, wb As Workbook, choix As Variant, col As Long
    c.Validation.Delete
    If Len(liste) <= 255 Then
        c.Validation.Add xlValidateList, xlValidAlertStop, , liste
        c.Validation.ShowError = False
        Exit Sub
    End If
    Set wb = c.Worksheet.Parent
    On Error Resume Next
    Set wl = wb.Worksheets("Listes")
    On Error GoTo 0
    If wl Is Nothing Then
        Set wl = wb.Worksheets.Add(After:=wb.Worksheets(wb.Worksheets.Count))
        wl.Name = "Listes"
        wl.Visible = xlSheetHidden
        c.Worksheet.Activate
    End If
    col = 1
    Do While wl.Cells(1, col).Value <> "" And wl.Cells(1, col).Value <> nom
        col = col + 1
    Loop
    choix = Split(liste, ",")
    wl.Columns(col).ClearContents
    wl.Cells(1, col).Value = nom
    wl.Cells(2, col).Resize(UBound(choix) + 1, 1).Value = Application.Transpose(choix)
    c.Validation.Add xlValidateList, xlValidAlertStop, , "=Listes!" & wl.Cells(2, col).Resize(UBound(choix) + 1, 1).Address
    c.Validation.ShowError = False
End Sub
Public Function ChargeRevetement(typeRevetement As String) As Double
    Select Case typeRevetement
        Case "Carrelage grès cérame":    ChargeRevetement = 0.5
        Case "Dalles épaisses (marbre)": ChargeRevetement = 1
        Case "Parquet traditionnel":     ChargeRevetement = 0.25
        Case "Sols minces":              ChargeRevetement = 0.1
    End Select
End Function
Public Function PoidsVolumique(typeElement As String) As Double
    Select Case typeElement
        Case "Poutre BA", "Poteau BA":                 PoidsVolumique = 25
        Case "Plancher dalle pleine", "Plancher à poutrelles": PoidsVolumique = 25
        Case "Semelle BA", "Semelle filante", "Semelle isolée":       PoidsVolumique = 25
        Case "Semelle béton non armé":                 PoidsVolumique = 24
        Case "Semelle gros béton":                     PoidsVolumique = 22
        Case "Semelle maçonnerie de moellons":         PoidsVolumique = 23
        Case "Poutre bois", "Poteau bois":             PoidsVolumique = 6
        Case "Poutre métallique", "Poteau métallique": PoidsVolumique = 78.5
    End Select
End Function
Public Function PoidsVolumiqueMur(typeMur As String) As Double
    Select Case NatureMur(typeMur)
        Case "Agglos creux":     PoidsVolumiqueMur = 9
        Case "Agglos pleins":    PoidsVolumiqueMur = 20
        Case "Blocs à bancher":  PoidsVolumiqueMur = 24
        Case "Béton banché":     PoidsVolumiqueMur = 25
        Case "Briques creuses":  PoidsVolumiqueMur = 9
        Case "Briques Monomur":  PoidsVolumiqueMur = 8
        Case "Briques pleines":  PoidsVolumiqueMur = 18
        Case "Pierre de taille": PoidsVolumiqueMur = 22
    End Select
End Function
Public Sub MajLigne(ws As Worksheet, ligne As Long, Optional dc As Long = 0)
    Dim typeElement As String, texteNote As String
    typeElement = CStr(ws.Cells(ligne, 2 + dc).Value)
    If typeElement = "Non" Then
        ws.Range(ws.Cells(ligne, 3 + dc), ws.Cells(ligne, 4 + dc)).ClearContents
        ws.Cells(ligne, 9 + dc).ClearContents
        ws.Range(ws.Cells(ligne, 5 + dc), ws.Cells(ligne, 8 + dc)).Interior.Pattern = xlNone
        If Not enRemplissage Then FormulesSemelleIsolee ws
        Exit Sub
    End If
    If Left(typeElement, 7) = "Toiture" Then
        ws.Range(ws.Cells(ligne, 3 + dc), ws.Cells(ligne, 4 + dc)).ClearContents
        ws.Range(ws.Cells(ligne, 9 + dc), ws.Cells(ligne, 11 + dc)).ClearContents
        ws.Cells(ligne + 1, 3 + dc).ClearContents
        If ChargeToiture(typeElement) > 0 Then
            ws.Cells(ligne + 1, 4 + dc).Formula = "=" & Replace(CStr(ChargeToiture(typeElement)), ",", ".") & "/COS(RADIANS(" & PenteToiture(typeElement) & "))"
        Else
            ws.Cells(ligne + 1, 4 + dc).ClearContents
        End If
        ws.Cells(ligne + 1, 9 + dc).FormulaR1C1 = "=IF(RC[-7]="""","""",N(RC[-2])*(N(RC[-6])*N(RC[-3])+N(RC[-5])))"
        AfficherEtages ws
    ElseIf Left(typeElement, 3) = "RDC" Then
        AfficherEtages ws
    ElseIf EstMur(typeElement) Then
        MajEpaisseurMur ws, ligne, dc
    ElseIf Left(typeElement, 8) = "Plancher" Then
        MajPlancher ws, ligne, typeElement, dc
        ws.Cells(ligne, 9 + dc).FormulaR1C1 = "=IF(RC[-7]="""","""",(N(RC[-6])*N(RC[-3])+N(RC[-5]))*N(RC[-2]))"
    ElseIf ChargeRevetement(typeElement) > 0 Then
        ws.Cells(ligne, 3 + dc).ClearContents
        ws.Cells(ligne, 4 + dc).Value = ChargeRevetement(typeElement)
        ws.Cells(ligne, 9 + dc).FormulaR1C1 = "=IF(RC[-7]="""","""",N(RC[-5])*N(RC[-2]))"
    ElseIf PoidsVolumique(typeElement) > 0 Then
        ws.Cells(ligne, 3 + dc).Value = PoidsVolumique(typeElement)
        ws.Cells(ligne, 4 + dc).ClearContents
        If Left(typeElement, 6) = "Poteau" Then ws.Cells(ligne, 9 + dc).FormulaR1C1 = "=IF(R2C[8]=""Mixte"","""",IF(RC[-7]="""","""",RC[-6]*RC[-4]*RC[-3]+RC[-5]*RC[-4]))"
        If Left(typeElement, 7) = "Semelle" Then ws.Cells(ligne, 9 + dc).FormulaR1C1 = "=IF(RC[-7]="""","""",RC[-6]*RC[-4]*RC[-3]+RC[-5]*RC[-4])"
        If Left(typeElement, 6) = "Poutre" Then ws.Cells(ligne, 9 + dc).FormulaR1C1 = "=IF(R2C[8]=""Mixte"","""",IF(RC[-7]="""","""",RC[-6]*RC[-4]*RC[-3]+RC[-5]*RC[-4]))"
        If typeElement = "Semelle isolée" Then
            ws.Range(ws.Cells(ligne, 5 + dc), ws.Cells(ligne, 8 + dc)).Interior.Color = COUL_SAISIE
        ElseIf Left(typeElement, 7) = "Semelle" Then
            ws.Range(ws.Cells(ligne, 5 + dc), ws.Cells(ligne, 6 + dc)).Interior.Color = COUL_SAISIE
            ws.Cells(ligne, 8 + dc).Interior.Pattern = xlNone
            If TypeTableau(ws, dc) = "Semelle isolée" Then
                ws.Cells(ligne, 7 + dc).Interior.Color = COUL_SAISIE
            Else
                ws.Cells(ligne, 7 + dc).Interior.Pattern = xlNone
            End If
        End If
        If Left(typeElement, 6) = "Poutre" Or Left(typeElement, 6) = "Poteau" Then
            ws.Range(ws.Cells(ligne, 5 + dc), ws.Cells(ligne, 6 + dc)).Interior.Color = COUL_SAISIE
            ws.Range(ws.Cells(ligne, 7 + dc), ws.Cells(ligne, 8 + dc)).Interior.Color = COUL_SAISIE
        End If
        If typeElement = "Semelle isolée" Then ws.Cells(ligne, 9 + dc).FormulaR1C1 = "=IF(R2C[8]=""Mixte"","""",IF(RC[-7]="""","""",RC[-6]*RC[-4]*RC[-3]))"
        If Left(typeElement, 6) = "Poutre" Then
            texteNote = "Hauteur h de la poutre : si une dalle est présente, prendre " & "h = hauteur totale de la poutre - épaisseur de la dalle " & "(retombée seule), pour ne pas compter deux fois le béton de la dalle."
            On Error Resume Next
            Application.Run "CommentaireImage.CommentaireImage", ws.Cells(ligne, 6 + dc), texteNote
            If Err.Number <> 0 Then
                Err.Clear
                ws.Cells(ligne, 6 + dc).ClearComments
                CallByName ws.Cells(ligne, 6 + dc), "AddCommentThreaded", VbMethod, texteNote
                If Err.Number <> 0 Then
                    Err.Clear
                    ws.Cells(ligne, 6 + dc).AddComment texteNote
                End If
            End If
            On Error GoTo 0
        End If
    End If
    If Not enRemplissage Then FormulesSemelleIsolee ws
End Sub
Public Sub MajPlancher(ws As Worksheet, ligne As Long, typePlancher As String, Optional dc As Long = 0)
    ws.Cells(ligne, 3 + dc).ClearContents
    ws.Cells(ligne, 4 + dc).Value = PoidsPlancher(typePlancher)
End Sub
Public Function PoidsPlancher(nom As String) As Double
    If InStr(1, nom, "dalle pleine", vbTextCompare) > 0 Then
        PoidsPlancher = 25 * EpaisseurMur(nom)
    ElseIf InStr(1, nom, "hourdis", vbTextCompare) > 0 Then
        Select Case Trim(Mid(nom, InStrRev(nom, " ") + 1))
            Case "12+5": PoidsPlancher = 2.75
            Case "13+4": PoidsPlancher = 2.7
            Case "16+4": PoidsPlancher = 2.85
            Case "20+5": PoidsPlancher = 3.45
            Case Else:   PoidsPlancher = 2.85
        End Select
    ElseIf InStr(1, nom, "bois", vbTextCompare) > 0 Then
        PoidsPlancher = 1.5
    End If
End Function
Public Sub MajEpaisseurMur(ws As Worksheet, ligne As Long, Optional dc As Long = 0)
    Dim typeMur As String, e As Double
    typeMur = CStr(ws.Cells(ligne, 2 + dc).Value)
    e = EpaisseurMur(typeMur)
    If e <= 0 Then Exit Sub
    ws.Cells(ligne, 5 + dc).Validation.Delete
    ws.Cells(ligne, 5 + dc).ClearContents
    ws.Cells(ligne, 6 + dc).Validation.Delete
    ws.Cells(ligne, 3 + dc).ClearContents
    ws.Cells(ligne, 4 + dc).Formula = "=" & Replace(CStr(PoidsVolumiqueMur(typeMur)), ",", ".") & "*" & Replace(CStr(e), ",", ".") & IIf(InStr(1, typeMur, SUFFIXE_MUR, vbTextCompare) > 0, "+" & Replace(CStr(ENDUIT_ISOLANT), ",", "."), "")
    ws.Cells(ligne, 9 + dc).FormulaR1C1 = "=IF(RC[-7]="""","""",(100-R1C)/100*RC[-5]*RC[-3])"
End Sub
Public Sub AfficherEtages(ws As Worksheet)
    Dim niveau As Long, rdc As String, terrasse As Boolean, nSS As Long, bloc As String
    Dim typeF As String, r As Long, k As Long, nb As Long, t As String, rFin As Long
    Dim cache As Boolean, numE As Long, revPl As Boolean, nSem As Long, sem As Boolean
    rFin = LigneMatrice(ws) - 1
    ws.Range(ws.Rows(5), ws.Rows(rFin)).Hidden = False
    terrasse = (CStr(ws.Range("B5").Value) = "Toiture terrasse")
    rdc = CStr(ws.Range("C1").Value)
    nSS = 0
    If InStr(rdc, "+1SS") > 0 Then nSS = 1
    If InStr(rdc, "+2SS") > 0 Then nSS = 2
    niveau = 0
    If Left(rdc, 2) = "R+" Then niveau = Val(Mid(rdc, 3))
    typeF = CStr(ws.Range("M1").Value)
    nb = NbTableaux(ws)
    For r = 5 To rFin
        t = TypeLigne(ws, r)
        If Left(t, 5) = "TOTAL" Then Exit For
        If Left(t, 7) = "Toiture" Then
            bloc = "T"
        ElseIf Left(t, 6) = "Étage " Then
            bloc = "E": numE = Val(Mid(t, 7))
        ElseIf t = "RDC" Then
            bloc = "R"
        ElseIf t = "Sous-sol 1" Or t = "Vide sanitaire 1" Then
            bloc = "S1"
        ElseIf t = "Sous-sol 2" Or t = "Vide sanitaire 2" Then
            bloc = "S2"
        ElseIf t = "Vide sanitaire" Then
            bloc = "V"
        ElseIf t = "Soubassement" Then
            bloc = "B": nSem = 0
        End If
        Select Case bloc
            Case "E": cache = (numE > niveau)
            Case "S1": cache = (nSS < 1)
            Case "S2": cache = (nSS < 2)
            Case "V": cache = True
            Case Else: cache = False
        End Select
        revPl = (InStr("," & REVETEMENTS & ",", "," & t & ",") > 0 Or Left(t, 8) = "Plancher")
        If revPl Then
            If bloc = "T" And Not terrasse Then cache = True
            If bloc = "R" And nSS = 0 Then cache = True
            If bloc = "S1" And nSS < 2 Then cache = True
        End If
        If t = LIGNE_POIDS_TOITURE And terrasse Then cache = True
        sem = (bloc = "B" And Left(t, 7) = "Semelle")
        If sem Then
            nSem = nSem + 1
            If nSem = 1 And (t = "Semelle BA" Or t = "Semelle filante" Or t = "Semelle isolée") Then
                For k = 0 To nb - 1
                    If Left(CStr(ws.Cells(r, 2 + k * PAS_MUR).Value), 7) = "Semelle" Then ws.Cells(r, 2 + k * PAS_MUR).Value = IIf(typeF = "Semelle isolée", "Semelle isolée", "Semelle filante")
                Next k
                t = TypeLigne(ws, r)
            End If
            If nSem = 2 And typeF <> "Mixte" Then cache = True
        ElseIf (typeF = "Semelle filante" And t = "Semelle BA") Or (typeF <> "Semelle filante" And t = "Semelle filante") Then
            For k = 0 To nb - 1
                If CStr(ws.Cells(r, 2 + k * PAS_MUR).Value) = t Then ws.Cells(r, 2 + k * PAS_MUR).Value = IIf(t = "Semelle BA", "Semelle filante", "Semelle BA")
            Next k
            t = CStr(ws.Range("B" & r).Value)
        End If
        If typeF = "Semelle filante" And (Left(t, 6) = "Poutre" Or Left(t, 6) = "Poteau") Then cache = True
        If cache Then ws.Rows(r).Hidden = True
        If ws.Range("C" & r).Interior.Pattern <> xlNone Then
            For k = 0 To nb - 1
                With ws.Range(ws.Cells(r, 7 + k * PAS_MUR), ws.Cells(r, 8 + k * PAS_MUR))
                    If Left(t, 6) = "Poutre" Or Left(t, 6) = "Poteau" Or t = "Semelle isolée" Then
                        .Interior.Color = COUL_SAISIE
                        ws.Range(ws.Cells(r, 5 + k * PAS_MUR), ws.Cells(r, 6 + k * PAS_MUR)).Interior.Color = COUL_SAISIE
                    ElseIf sem And TypeTableau(ws, k * PAS_MUR) = "Mixte" Then
                        .Interior.Pattern = xlNone
                        ws.Range(ws.Cells(r, 5 + k * PAS_MUR), ws.Cells(r, 6 + k * PAS_MUR)).Interior.Color = COUL_SAISIE
                    ElseIf TypeTableau(ws, k * PAS_MUR) = "Semelle isolée" Or (typeF = "Mixte" And Left(t, 6) = "Poteau") Then
                        .Interior.Color = COUL_SAISIE
                    ElseIf bloc = "B" And typeF = "Semelle filante" Then
                        .Interior.Pattern = xlNone
                    ElseIf bloc = "B" Then
                        .Cells(1, 1).Interior.Color = COUL_SAISIE
                        .Cells(1, 2).Interior.Pattern = xlNone
                    Else
                        .Interior.Pattern = xlNone
                    End If
                End With
                If revPl Then
                    ws.Cells(r, 7 + k * PAS_MUR).Interior.Color = COUL_SAISIE
                    ws.Cells(r, 5 + k * PAS_MUR).Interior.Pattern = xlNone
                    If InStr("," & REVETEMENTS & ",", "," & t & ",") > 0 Then
                        ws.Cells(r, 6 + k * PAS_MUR).Interior.Pattern = xlNone
                        ws.Cells(r, 8 + k * PAS_MUR).Interior.Pattern = xlNone
                    End If
                End If
                If EstMur(t) Then ws.Cells(r, 5 + k * PAS_MUR).Interior.Pattern = xlNone
                If Left(t, 8) = "Plancher" Then ws.Cells(r, 6 + k * PAS_MUR).Interior.Pattern = xlNone
                If Left(t, 6) = "Poutre" Or Left(t, 6) = "Poteau" Or t = "Semelle isolée" Then
                    ws.Cells(r, 8 + k * PAS_MUR).Interior.Color = COUL_SAISIE
                Else
                    ws.Cells(r, 8 + k * PAS_MUR).Interior.Pattern = xlNone
                    ws.Cells(r, 8 + k * PAS_MUR).ClearContents
                End If
                If t = LIGNE_POIDS_TOITURE Then
                    ws.Range(ws.Cells(r, 5 + k * PAS_MUR), ws.Cells(r, 6 + k * PAS_MUR)).Interior.Pattern = xlNone
                    ws.Cells(r, 7 + k * PAS_MUR).Interior.Color = COUL_SAISIE
                End If
                If CStr(ws.Cells(r, 2 + k * PAS_MUR).Value) = "Non" Then ws.Range(ws.Cells(r, 5 + k * PAS_MUR), ws.Cells(r, 8 + k * PAS_MUR)).Interior.Pattern = xlNone
            Next k
        End If
        If Left(t, 7) = "Semelle" And t <> "Semelle isolée" Then
            For k = 0 To nb - 1
                ws.Cells(r, 8 + k * PAS_MUR).Interior.Pattern = xlNone
                ws.Cells(r, 8 + k * PAS_MUR).ClearContents
            Next k
        End If
        If Left(t, 10) = "Sous-total" Then bloc = ""
    Next r
    For k = 0 To nb - 1
        ws.Columns(9 + k * PAS_MUR).Hidden = False
        ws.Columns(11 + k * PAS_MUR).Hidden = False
        ws.Columns(10 + k * PAS_MUR).Hidden = False
        ws.Columns(13 + k * PAS_MUR).Hidden = (typeF = "Semelle filante")
        ws.Columns(17 + k * PAS_MUR).Hidden = (typeF = "Semelle filante")
        ws.Range(ws.Cells(5, 8 + k * PAS_MUR), ws.Cells(rFin, 8 + k * PAS_MUR)).ClearContents
        ws.Columns(8 + k * PAS_MUR).Hidden = True
    Next k
    LibellesNombre ws
    NumeroterTableaux ws, nb
    FormulesSemelleIsolee ws
    AjusterCellules ws
    MasquerLignePoteaux ws
End Sub
Public Sub FormulesSemelleIsolee(ws As Worksheet)
    Dim r As Long, r0 As Long, rFin As Long, rP As Long, i As Long, k As Long, nb As Long
    Dim t As String, titre As Boolean, rPo As Long, porteur As Boolean, typeF As String, rM As Long, rA As Long
    Dim soub As Boolean, rS As Long, fJ As String, revPl As Boolean, fI As String, toit As Boolean
    rFin = LigneMatrice(ws) - 1
    typeF = CStr(ws.Range("M1").Value)
    nb = NbTableaux(ws)
    For r = 5 To rFin
        t = TypeLigne(ws, r)
        If Left(t, 5) = "TOTAL" Then Exit For
        titre = (Left(t, 7) = "Toiture" Or Left(t, 6) = "Étage " Or t = "RDC" Or Left(t, 8) = "Sous-sol" Or Left(t, 14) = "Vide sanitaire" Or t = "Soubassement")
        If titre Then r0 = r
        If Left(t, 10) = "Sous-total" And r0 > 0 Then
            rP = 0
            For i = r0 + 1 To r - 1
                If Left(TypeLigne(ws, i), 6) = "Poutre" Then rP = i: Exit For
            Next i
            rPo = 0
            For i = r0 + 1 To r - 1
                If Left(TypeLigne(ws, i), 6) = "Poteau" Then rPo = i: Exit For
            Next i
            soub = (CStr(ws.Range("B" & r0).Value) = "Soubassement")
            toit = (Left(CStr(ws.Range("B" & r0).Value), 7) = "Toiture")
            rA = rP: rS = 0
            If soub Then
                rA = 0
                For i = r0 + 1 To r - 1
                    If Left(TypeLigne(ws, i), 7) = "Semelle" Then rS = i: Exit For
                Next i
            End If
            rM = 0
            For i = r0 + 1 To r - 1
                If EstMur(CStr(ws.Range("B" & i).Value)) Then rM = i: Exit For
            Next i
            For k = 0 To nb - 1
                porteur = False
                If rA > 0 Then porteur = (CStr(ws.Cells(rA, 2 + k * PAS_MUR).Value) <> "Non")
                If rPo > 0 And Not porteur Then porteur = (CStr(ws.Cells(rPo, 2 + k * PAS_MUR).Value) <> "Non")
                If typeF = "Semelle filante" Then porteur = False
                For i = r0 + 1 To r - 1
                    If EstMur(CStr(ws.Cells(i, 2 + k * PAS_MUR).Value)) Then
                        If soub And (rS > 0 Or rPo > 0) Then ws.Cells(i, 9 + k * PAS_MUR).FormulaR1C1 = "=IF(OR(RC[-7]="""",NOT(" & ExprPorteur(rS, rPo, True, -7) & ")),"""",(100-R1C)/100*RC[-5]*RC[-3])"
                        If porteur Then
                            ws.Cells(i, 7 + k * PAS_MUR).Interior.Color = COUL_SAISIE
                        Else
                            ws.Cells(i, 7 + k * PAS_MUR).Interior.Pattern = xlNone
                        End If
                    End If
                Next i
            Next k
            For k = 0 To nb - 1
                ws.Range(ws.Cells(r0 + 1, 9 + k * PAS_MUR), ws.Cells(r, 9 + k * PAS_MUR)).FormatConditions.Delete
            Next k
            For i = r0 + 1 To r - 1
                t = TypeLigne(ws, i)
                revPl = (InStr("," & REVETEMENTS & ",", "," & t & ",") > 0 Or Left(t, 8) = "Plancher")
                For k = 0 To nb - 1
                    fJ = ""
                    If Left(t, 6) = "Poutre" Or Left(t, 6) = "Poteau" Or t = "Semelle isolée" Then
                        fJ = "IF(OR(RC[-8]="""",RC[-8]=""Non""),""""," & "N(RC[-7])*N(RC[-5])*N(RC[-4])*N(RC[-3])*IF(RC[-2]="""",1,N(RC[-2])))"
                    ElseIf t <> "" Then
                        If rA > 0 Or rPo > 0 Then
                            fJ = "IF(RC[-8]="""","""",IF(OR(R2C[7]=""Semelle " & "isolée"",AND(R2C[7]=""Mixte""," & ExprPorteur(rA, rPo, True) & "))," & "N(RC[-1])*" & IIf(EstMur(t), "N(RC[-3])", IIf(revPl, IIf(rP > 0, "N(R" & rP & "C[-3])", "0"), ExprLongueur(rP, rM, True))) & ",""""))"
                        Else
                            fJ = "IF(RC[-8]="""","""",IF(R2C[7]=""Semelle isolée"",0,""""))"
                        End If
                    Else
                        fJ = ""
                    End If
                    If fJ <> "" And soub And rPo > 0 Then fJ = "IF(NOT(" & ExprPorteur(0, rPo, True) & "),""""," & fJ & ")"
                    If toit And fJ <> "" And Left(t, 6) <> "Poutre" Then fJ = "IF(RC[-8]="""","""",IF(R1C13=""Semelle filante"","""",N(RC[-1])*" & IIf(rP > 0, "N(R" & rP & "C[-3])", "0") & "))"
                    fI = ""
                    If ws.Cells(i, 9 + k * PAS_MUR).HasFormula Then fI = FormuleSansPoteau(ws.Cells(i, 9 + k * PAS_MUR).FormulaR1C1)
                    If toit And fI <> "" And Left(t, 6) <> "Poutre" Then
                        ws.Cells(i, 9 + k * PAS_MUR).FormulaR1C1 = "=IF(AND(R1C13<>""Semelle filante"",TRUE),""""," & fI & ")"
                        If fJ <> "" Then fJ = Replace(fJ, "N(RC[-1])", "N(" & DecalerR1C1(fI, -1) & ")")
                    ElseIf rPo > 0 And fI <> "" Then
                        ws.Cells(i, 9 + k * PAS_MUR).FormulaR1C1 = "=IF(AND(R1C13<>""Semelle filante"",R" & rPo & "C[-7]<>""Non"",R" & rPo & "C[-7]<>""""),""""," & fI & ")"
                        If fJ <> "" Then fJ = Replace(fJ, "N(RC[-1])", "N(" & DecalerR1C1(fI, -1) & ")")
                    ElseIf fI <> "" Then
                        ws.Cells(i, 9 + k * PAS_MUR).FormulaR1C1 = "=" & fI
                    End If
                    If fJ <> "" Then ws.Cells(i, 10 + k * PAS_MUR).FormulaR1C1 = "=" & fJ
                Next k
            Next i
            r0 = 0
        End If
    Next r
End Sub
Public Sub AjusterCellules(ws As Worksheet)
    Dim c As Range, vis As Range, w() As Double, k As Long
    On Error Resume Next
    ReDim w(1 To ws.UsedRange.Columns.Count)
    For k = 1 To ws.UsedRange.Columns.Count
        w(k) = ws.UsedRange.Columns(k).ColumnWidth
    Next k
    Set vis = ws.UsedRange.SpecialCells(xlCellTypeVisible)
    If Not vis Is Nothing Then
        vis.EntireColumn.AutoFit
        vis.EntireRow.AutoFit
    End If
    For k = 1 To ws.UsedRange.Columns.Count
        Set c = ws.UsedRange.Columns(k)
        If Not c.EntireColumn.Hidden Then
            If c.ColumnWidth < w(k) Then c.ColumnWidth = w(k)
            If c.ColumnWidth > 60 Then c.ColumnWidth = 60
        End If
    Next k
    On Error GoTo 0
End Sub
Public Sub InsererElement()
    Dim ws As Worksheet, r As Long, t As String, tPrec As String
    Set ws = ActiveSheet
    r = ActiveCell.Row
    If r <= 5 Or r >= LigneMatrice(ws) - 1 Then
        MsgBox "Sélectionnez une ligne du tableau de descente de charges (dans un étage, sous " & "son titre), puis relancez InsererElement.", vbExclamation
        Exit Sub
    End If
    t = CStr(ws.Range("B" & r).Value)
    tPrec = CStr(ws.Range("B" & r - 1).Value)
    If Left(tPrec, 10) = "Sous-total" Or Left(t, 5) = "TOTAL" Then
        MsgBox "La ligne doit être insérée dans un étage, entre son titre et son sous-total.", vbExclamation
        Exit Sub
    End If
    Application.ScreenUpdating = False
    Application.EnableEvents = False
    ws.Rows(r).Insert Shift:=xlDown
    ws.Rows(r - 1).Copy Destination:=ws.Rows(r)
    If ws.Range("B" & r - 1).Font.Bold Then
        ws.Range("B" & r).Font.Bold = False
        ws.Range("B" & r).ClearContents
    End If
    Application.CutCopyMode = False
    Application.EnableEvents = True
    AfficherEtages ws
    Application.ScreenUpdating = True
    ws.Range("B" & r).Select
End Sub
Public Sub EntetesCharges(ws As Worksheet)
    Dim t As Variant, c As Long
    t = Array("Charges permanentes G (kN/ml)", "Charge permanente G (kN)", "Charge d'exploitation q (kN/m²)", "Charge d'exploitation Q (kN/ml)", "Charge d'exploitation Q (kN)", ChrW(931) & "Q (kN/ml)", ChrW(945) & "n", ChrW(945) & "n × " & ChrW(931) & "Q (kN/ml)", ChrW(931) & "Q (kN)")
    For c = 0 To 8
        With ws.Cells(3, 9 + c)
            If Not .MergeCells Then ws.Range(ws.Cells(3, 9 + c), ws.Cells(4, 9 + c)).Merge
            .MergeArea.Cells(1, 1).Value = t(c)
        End With
    Next c
    ws.Range("H4").Value = "Nombre de poutres / poteaux"
End Sub
Public Function TypeLigne(ws As Worksheet, r As Long) As String
    Dim f As String
    TypeLigne = CStr(ws.Range("B" & r).Value)
    If TypeLigne <> "Non" Then Exit Function
    On Error Resume Next
    f = ws.Range("B" & r).Validation.Formula1
    On Error GoTo 0
    If f <> "" And Left(f, 1) <> "=" Then TypeLigne = Split(f, ",")(0)
End Function
Public Function ExprPorteur(rP As Long, rPo As Long, enR1C1 As Boolean, Optional decB As Long = -8) As String
    Dim s As String, r As Variant, b As String
    For Each r In Array(rP, rPo)
        If CLng(r) > 0 Then
            b = IIf(enR1C1, "R" & r & "C[" & decB & "]", "B" & r)
            s = s & ",AND(" & b & "<>""Non""," & b & "<>"""")"
        End If
    Next r
    If s = "" Then ExprPorteur = "FALSE" Else ExprPorteur = "OR(" & Mid(s, 2) & ")"
End Function
Public Function ExprLongueur(rP As Long, rM As Long, enR1C1 As Boolean) As String
    Dim lP As String, lM As String
    lM = "0"
    If rM > 0 Then lM = IIf(enR1C1, "N(R" & rM & "C[-3])", "N(G" & rM & ")")
    If rP > 0 Then
        lP = IIf(enR1C1, "N(R" & rP & "C[-3])", "N(G" & rP & ")")
        ExprLongueur = "IF(" & ExprPorteur(rP, 0, enR1C1) & "," & lP & "," & lM & ")"
    Else
        ExprLongueur = lM
    End If
End Function
Public Function FormuleSansPoteau(ByVal f As String) As String
    Dim p As Long
    f = Mid(f, 2)
    If Left(f, 32) = "IF(AND(R1C13<>""Semelle filante""," Then
        p = InStr(f, "),"""",")
        If p > 0 Then f = Mid(f, p + 5, Len(f) - p - 5)
    End If
    FormuleSansPoteau = f
End Function
Public Function DecalerR1C1(f As String, dc As Long) As String
    Dim i As Long, j As Long, k As Long, n As Long, ch As String, prev As String, res As String
    Dim dansTexte As Boolean, off As Long
    n = Len(f): i = 1
    Do While i <= n
        ch = Mid(f, i, 1)
        If ch = """" Then
            dansTexte = Not dansTexte
            res = res & ch: i = i + 1
        ElseIf Not dansTexte And ch = "R" And Not (prev Like "[A-Za-z0-9_.]") Then
            j = i + 1
            If Mid(f, j, 1) = "[" Then
                j = InStr(j, f, "]") + 1
            Else
                Do While Mid(f, j, 1) Like "#": j = j + 1: Loop
            End If
            If Mid(f, j, 1) = "C" And Not (Mid(f, j + 1, 1) Like "[A-BD-Za-z]") Then
                k = j + 1
                If Mid(f, k, 1) = "[" Then
                    off = CLng(Mid(f, k + 1, InStr(k, f, "]") - k - 1))
                    k = InStr(k, f, "]") + 1
                    res = res & Mid(f, i, j - i) & IIf(off + dc = 0, "C", "C[" & off + dc & "]")
                ElseIf Mid(f, k, 1) Like "#" Then
                    Do While Mid(f, k, 1) Like "#": k = k + 1: Loop
                    res = res & Mid(f, i, k - i)
                Else
                    res = res & Mid(f, i, j - i) & IIf(dc = 0, "C", "C[" & dc & "]")
                End If
                i = k
            Else
                res = res & ch: i = i + 1
            End If
        Else
            res = res & ch: i = i + 1
        End If
        prev = Right(res, 1)
    Loop
    DecalerR1C1 = res
End Function
Public Sub LibellesNombre(ws As Worksheet)
    Dim typeF As String
    typeF = CStr(ws.Range("M1").Value)
    ws.Range("F1").Value = IIf(typeF = "Semelle isolée", "Entrez le nombre de poteaux", "Entrez le nombre de murs")
    If typeF = "Mixte" Then
        ws.Range("O1").Value = "Entrez le nombre de poteaux"
        ws.Range("O1").Font.Bold = True
        With ws.Range("P1")
            If Val(.Value) < 0 Or Not IsNumeric(.Value) Then .Value = 0
            If IsEmpty(.Value) Then .Value = 0
            .Validation.Delete
            .Validation.Add xlValidateWholeNumber, xlValidAlertStop, xlBetween, "0", "50"
            .Interior.Color = COUL_SAISIE
            .Font.Bold = True
            .NumberFormat = "0"
            .HorizontalAlignment = xlCenter
            .BorderAround xlContinuous, xlMedium
        End With
    Else
        ws.Range("O1").ClearContents
        ws.Range("P1").Validation.Delete
        ws.Range("P1").ClearFormats
        ws.Range("P1").NumberFormat = ";;;"
    End If
End Sub
