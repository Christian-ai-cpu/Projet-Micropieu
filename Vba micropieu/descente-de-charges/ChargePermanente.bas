Attribute VB_Name = "ChargePermanente"
Option Explicit
' Couleurs de la charte graphique GEOSKILLS (Bleu Nuit, Bleu Foncé, Bleu Océan, Vert Émeraude ; module Charte)
Private Const COUL_SAISIE As Long = 8964355        ' RGB(3, 201, 136) : Vert Émeraude (cellules à saisir)
Private Const COUL_CALCUL As Long = 16777215       ' RGB(255, 255, 255) : Blanc (valeurs calculées)

' Module « Charge permanente » : remplissage du tableau des charges permanentes G.
' Listes déroulantes sous « Désignation de l'ouvrage », à partir de B5.
' Descente de charges en kN/ml pour un mur : G = b × (γ × h + g), b = largeur reprise (m).
' Chaque bloc se termine par une ligne « Sous-total » (somme du bloc en G).
' Colonnes : B désignation, C gamma, D g, E b, F h, G linéaire l, H nombre n, I G (kN/ml),
' J G poteaux (kN) = gamma x b x h x e x n, K Q, L ΣQ, M αn, N αn x ΣQ.
' La charge d'exploitation Q (colonne K) est remplie par le module ChargeExploitation.
'   B5 à B10  : Toiture (liste), Poids surfacique de la toiture, Revêtement, Plancher,
'               Poutre, Sous-total
'               Toiture : fermettes industrielles + tuiles, fermettes industrielles +
'               ardoises, charpente traditionnelle bois massif, chacune avec la pente
'               du versant dans la désignation (18, 20, 25, 30 ou 45°), ou toiture
'               terrasse. Toiture en pente : ligne « Poids surfacique de la toiture » (6) avec le poids
'               surfacique D = g / cos(pente) (voir ChargeToiture), linéaire l saisi en G et
'               G = l × D. Toiture terrasse : lignes Revêtement et Plancher (7 et 8)
'               à la place de cette ligne.
'   B11 à B17 : Étage 5, Revêtement, Plancher, Poutre, Poteau, Mur, Sous-total
'   ...
'   B39 à B45 : Étage 1, Revêtement, Plancher, Poutre, Poteau, Mur, Sous-total
'   B46 à B52 : RDC (liste), Revêtement, Plancher, Poutre, Poteau, Mur, Sous-total
'               (toujours affiché). Liste en B46 : RDC, RDC+1SS (1 sous-sol),
'               RDC+2SS (2 sous-sols ; chaque sous-sol renommable en vide
'               sanitaire par la liste de son titre). Revêtement et
'               Plancher du RDC affichés sauf pour « RDC » seul.
'   B53 à B59 : Sous-sol 1, Revêtement, Plancher, Poutre, Poteau, Mur, Sous-total
'               (affiché pour RDC+1SS et RDC+2SS ; Revêtement et Plancher
'               seulement pour RDC+2SS)
'   B60 à B64 : Sous-sol 2, Poutre, Poteau, Mur, Sous-total (RDC+2SS seulement)
'   B65 à B68 : ancien bloc Vide sanitaire (toujours masqué)
'   Poteaux : G = gamma x b x h x e (hauteur e en colonne L), charge ponctuelle en kN
'   non comptée dans les sous-totaux (kN/ml)
'   B69 à B73 : Soubassement, Poteau, Semelle (liste par matériau), Mur, Sous-total
'               (toujours affiché)
' Une liste de plus de 255 caractères (limite d'Excel, ex. toitures) est écrite sur
' la feuille masquée « Listes » et la liste déroulante y renvoie (voir AjouterListe).
' Revêtement (au-dessus de chaque plancher) : charge permanente du revêtement de sol,
' sa valeur en kN/m² est mise en D (poids surfacique), voir ChargeRevetement.
' Sa charge se calcule par G = poids surfacique D × largeur b (kN/ml).
' Plancher (épaisseur e à saisir en F) : poids surfacique selon le type
'   dalle pleine      : 25 × e                    (C = 25, D vide)
'   à poutrelles      : 0,05 × 25 + (e - 0,05) × 11  (C vide, D = cette formule)
'   bois traditionnel : 1,5 kN/m²                 (C vide, D = 1,5)
' Ligne 74 : TOTAL G = somme des sous-totaux (G10 + G17 + ... + G73). Le sous-total
' d'un étage masqué vaut 0 (SOUS.TOTAL ignore les lignes masquées).
' Pour un mur : le type se choisit en B, l'épaisseur en E (liste adaptée au type),
' la hauteur h du mur se saisit en F, et :
'   D = poids volumique × épaisseur E + 0,2   (0,2 kN/m² d'enduits et d'isolant
'       thermique ou acoustique, voir ENDUIT_ISOLANT)
'   G = (100 - % d'ouvertures I1) / 100 × D × h   (kN/ml ; I1 pour le mur 1,
'       T1, AE1... pour les copies : chaque mur a son propre pourcentage)
' Pour une poutre ou un poteau : le poids volumique C est rempli selon le type.
' Les valeurs sont des ordres de grandeur à vérifier (normes, fabricants) :
' elles se modifient dans PoidsVolumique et PoidsVolumiqueMur.
' Seuls les étages jusqu'au niveau choisi en C1 sont affichés (voir AfficherEtages).

' Toitures en pente (type + pente du versant dans la désignation, voir ListeToitures)
Private Const TYPES_TOITURE As String = "Toiture fermettes industrielles + tuiles," & _
    "Toiture fermettes industrielles + ardoises,Toiture charpente traditionnelle bois massif"
Public Const LIGNE_POIDS_TOITURE As String = "Poids surfacique de la toiture"   ' ligne sous Toiture
Private Const PENTES As String = "18,20,25,30,45"   ' pentes des versants (°)

' Charte GEOSKILLS : saisies en vert émeraude clair, valeurs calculées en
' bleu très clair (comme les autres feuilles)
Private Const PLANCHERS As String = "Plancher dalle pleine,Plancher à poutrelles,Plancher bois traditionnel"
Private Const POUTRES As String = "Poutre BA,Poutre bois,Poutre métallique"
Private Const POTEAUX As String = "Poteau BA,Poteau bois,Poteau métallique"
Private Const SEMELLES As String = "Semelle BA,Semelle filante,Semelle béton non armé,Semelle gros béton," & _
    "Semelle maçonnerie de moellons"
Private Const REVETEMENTS As String = "Carrelage grès cérame,Dalles épaisses (marbre),Parquet traditionnel,Sols minces"
Private Const ENDUIT_ISOLANT As Double = 0.2   ' kN/m², enduits + isolant (ajouté aux murs)
' Intitulé des murs : type + « + enduit et isolant » (0,2 kN/m² compris dans D).
' La liste fait 255 caractères, le maximum accepté par Excel pour une liste.
Private Const SUFFIXE_MUR As String = " + enduit et isolant"
Private Const MURS As String = "Agglos béton creux + enduit et isolant," & _
    "Agglos béton plein + enduit et isolant,Béton banché + enduit et isolant," & _
    "Briques creuses + enduit et isolant,Briques Monomur + enduit et isolant," & _
    "Briques pleines + enduit et isolant,Pierre de taille + enduit et isolant"

' Niveaux d'étage (liste en C1) : RDC à R+5, sans, avec 1 ou 2 niveaux sous le RDC
' (sous-sol ou vide sanitaire, liste du titre Sous-sol n / Vide sanitaire n)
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
    Dim nomBloc As String, sousTotaux As String, k As Long

    ' Tableau à la disposition actuelle (colonnes B à N, en-tête « Charge des poteaux
    ' G (kN) » en J) : sinon recréé d'abord ; ligne 1 (niveau d'étage, nombre de murs,
    ' nombre de micropieux...) toujours remise en place
    If CStr(ActiveSheet.Range("H4").Value) <> "Nombre n" Then
        CreerTableauChargesPermanentesComplet
    Else
        CreerLigneNiveau ActiveSheet
    End If
    ' Lignes insérées (InsererElement) supprimées : le tableau est recréé à sa
    ' disposition standard (matrice des micropieux en ligne LIGNE_MATRICE)
    k = TrouverLigneMatrice(ActiveSheet)
    If k > LIGNE_MATRICE Then ActiveSheet.Range(ActiveSheet.Rows(5), ActiveSheet.Rows(4 + k - LIGNE_MATRICE)).Delete
    Application.ScreenUpdating = False       ' pas de scintillement pendant l'exécution
    Application.EnableEvents = False
    r = 5
    ' 6 = toiture, étages 5 à 1, 0 = RDC, -1 = sous-sol 1, -2 = sous-sol 2,
    ' -3 = vide sanitaire, -4 = soubassement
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
            listes = Array("Soubassement", POTEAUX, SEMELLES, MURS)
            nomBloc = "soubassement"
        Else
            listes = Array("Étage " & e, REVETEMENTS, PLANCHERS, POUTRES, POTEAUX, MURS)
            nomBloc = "étage " & e
        End If

        debut = r                            ' ligne de titre du bloc
        For i = 0 To UBound(listes)
            With ActiveSheet.Range("B" & r)
                .Validation.Delete
                ' Liste déroulante seulement s'il y a plusieurs choix
                If InStr(listes(i), ",") > 0 Then AjouterListe ActiveSheet.Range("B" & r), _
                    CStr(listes(i)), "Liste " & nomBloc
                .Value = Split(listes(i), ",")(0)
                .Font.Bold = (i = 0)          ' Toiture, Étage n, RDC et Soubassement en gras
                .IndentLevel = IIf(listes(i) = REVETEMENTS, 1, 0)   ' revêtement rattaché au plancher
            End With
            MajLigne ActiveSheet, r              ' poids volumique / surfacique
            ' Code couleur : désignation (liste) et dimensions b, h à saisir en vert ;
            ' poids volumique / surfacique et charge G calculés en bleu clair ; poteaux :
            ' profondeur e et nombre n à saisir, G (kN) = gamma x b x h x e x n en J
            With ActiveSheet
                If InStr(listes(i), ",") > 0 Then .Range("B" & r).Interior.Color = COUL_SAISIE
                If i > 0 Then
                    .Range("C" & r & ":D" & r & ",I" & r).Interior.Color = COUL_CALCUL
                    .Range("E" & r & ":F" & r).Interior.Color = COUL_SAISIE
                    If listes(i) = POTEAUX Then
                        .Range("G" & r & ":H" & r).Interior.Color = COUL_SAISIE
                        .Range("J" & r).Interior.Color = COUL_CALCUL
                    ElseIf e = -4 Then          ' soubassement : profondeur e de la semelle
                        .Range("G" & r).Interior.Color = COUL_SAISIE
                    End If
                End If
            End With
            r = r + 1
        Next i
        ' pas de charge sur le titre (toiture : charge sur la ligne « Poids surfacique de
        ' la toiture » juste en dessous)
        ActiveSheet.Range("I" & debut & ":J" & debut).ClearContents

        ' Ligne de sous-total sous le dernier élément du bloc
        With ActiveSheet
            .Range("B" & r).Validation.Delete
            .Range("B" & r).Value = "Sous-total " & nomBloc
            ' G (kN/ml) : éléments visibles du bloc (poteaux sans G en kN/ml) ; G (kN) :
            ' poteaux du bloc (gamma x b x h x e x n)
            ' (plage jusqu'à la ligne au-dessus du sous-total : les lignes insérées dans le
            ' bloc, voir InsererElement, sont comptées)
            .Range("I" & r).Formula = "=SUBTOTAL(109,I" & debut & ":INDEX(I:I,ROW()-1))"
            .Range("J" & r).ClearContents       ' pas de sous-total des G (kN) par étage
            .Range("B" & r & ":N" & r).Font.Bold = True
            .Range("B" & r).Font.Italic = True
            .Range("I" & r & ":N" & r).Interior.Color = COUL_CALCUL   ' G, G poteaux, Q, ΣQ, αn, αn × ΣQ
        End With
        sousTotaux = sousTotaux & ",I" & r
        r = r + 1
    Next e

    ' TOTAL G = somme des sous-totaux de tous les blocs
    With ActiveSheet
        .Range("B" & r).Value = "TOTAL (somme des sous-totaux)"
        .Range("I" & r).Formula = "=SUM(" & Mid(sousTotaux, 2) & ")"
        ' G (kN) : somme directe des lignes affichées (poteaux en fondation mixte, tous les
        ' éléments en semelle isolée), sans sous-total par étage
        .Range("J" & r).Formula = "=SUBTOTAL(109,J5:INDEX(J:J,ROW()-1))"
        .Range("B" & r & ":N" & r).Font.Bold = True
        .Range("I" & r & ":N" & r).Interior.Color = COUL_CALCUL
    End With

    AfficherEtages ActiveSheet

    ' Colonnes I (G kN/ml) et J (G kN) ajustées à leur contenu, avec un minimum pour le titre
    With ActiveSheet.Columns("I:J")
        .AutoFit
        If .Columns(1).ColumnWidth < 12 Then .Columns(1).ColumnWidth = 12
        If .Columns(2).ColumnWidth < 12 Then .Columns(2).ColumnWidth = 12
    End With
    Application.EnableEvents = True
    Application.ScreenUpdating = True
End Sub
' Épaisseurs possibles (en cm) selon le type de mur ; "" si ce n'est pas un mur.
' (le suffixe « + enduit et isolant » de l'intitulé est ignoré)
Public Function EpaisseursMur(typeMur As String) As String
    Select Case Replace(typeMur, SUFFIXE_MUR, "")
        Case "Agglos béton creux", "Agglos béton plein": EpaisseursMur = "15 cm,20 cm"
        Case "Béton banché":    EpaisseursMur = "20 cm,25 cm,30 cm"
        Case "Briques creuses": EpaisseursMur = "15 cm,20 cm,25 cm"
        Case "Briques Monomur": EpaisseursMur = "30 cm,37 cm"
        Case "Briques pleines": EpaisseursMur = "10 cm,21.5 cm,33 cm"
        Case "Pierre de taille": EpaisseursMur = "30 cm,40 cm,50 cm,60 cm"
    End Select
End Function

' Liste des toitures pour la désignation : chaque type de toiture en pente avec
' chaque pente de versant (ex. « Toiture fermettes industrielles + tuiles 18° »),
' puis la toiture terrasse. Plus de 255 caractères : voir AjouterListe.
Public Function ListeToitures() As String
    Dim t As Variant, p As Variant, s As String
    For Each t In Split(TYPES_TOITURE, ",")
        For Each p In Split(PENTES, ",")
            s = s & "," & t & " " & p & "°"
        Next p
    Next t
    ListeToitures = Mid(s, 2) & ",Toiture terrasse"
End Function

' Pente du versant (°) lue à la fin de la désignation (« ... 25° » -> 25) ; 0 sinon.
Public Function PenteToiture(nomToiture As String) As Double
    PenteToiture = Val(Mid(nomToiture, InStrRev(nomToiture, " ") + 1))
End Function

' Poids surfacique (kN/m² de versant) d'une toiture en pente selon son type
' (charpente + couverture), la pente en fin de désignation étant ignorée ; ramené
' à l'horizontale sur la ligne « Charge » (÷ cos de la pente) puis multiplié par la
' largeur reprise b ; 0 pour la toiture terrasse (calculée avec ses lignes
' Revêtement et Plancher). Ordres de grandeur à vérifier.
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

' Met une liste déroulante sur la cellule c. Au-delà de 255 caractères (limite
' d'Excel), les choix sont écrits dans une colonne de la feuille masquée « Listes »
' (titre nom en ligne 1) et la liste déroulante renvoie à cette colonne.
' Liste déroulante de la désignation : choix proposés, mais toute autre désignation
' peut être saisie (poids volumique / surfacique alors à saisir en C / D)
Public Sub AjouterListe(c As Range, liste As String, nom As String)
    Dim wl As Worksheet, wb As Workbook, choix As Variant, col As Long

    c.Validation.Delete
    If Len(liste) <= 255 Then
        c.Validation.Add xlValidateList, xlValidAlertStop, , liste
        c.Validation.ShowError = False      ' saisie libre admise (autre désignation)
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
        c.Worksheet.Activate                 ' la feuille ajoutée était devenue active
    End If
    ' Colonne de cette liste (même titre), sinon la première colonne libre
    col = 1
    Do While wl.Cells(1, col).Value <> "" And wl.Cells(1, col).Value <> nom
        col = col + 1
    Loop
    choix = Split(liste, ",")
    wl.Columns(col).ClearContents
    wl.Cells(1, col).Value = nom
    wl.Cells(2, col).Resize(UBound(choix) + 1, 1).Value = Application.Transpose(choix)
    c.Validation.Add xlValidateList, xlValidAlertStop, , "=Listes!" & _
        wl.Cells(2, col).Resize(UBound(choix) + 1, 1).Address
    c.Validation.ShowError = False          ' saisie libre admise (autre désignation)
End Sub

' Charge permanente (kN/m²) du revêtement de sol posé sur le plancher ; 0 sinon.
Public Function ChargeRevetement(typeRevetement As String) As Double
    Select Case typeRevetement
        Case "Carrelage grès cérame":    ChargeRevetement = 0.5   ' valeur donnée : 50, à vérifier
        Case "Dalles épaisses (marbre)": ChargeRevetement = 1
        Case "Parquet traditionnel":     ChargeRevetement = 0.25
        Case "Sols minces":              ChargeRevetement = 0.1
    End Select
End Function

' Poids volumique (kN/m³) d'une poutre, d'un poteau ou d'une semelle selon son type ; 0 sinon.
Public Function PoidsVolumique(typeElement As String) As Double
    Select Case typeElement
        Case "Poutre BA", "Poteau BA":                 PoidsVolumique = 25
        Case "Plancher dalle pleine", "Plancher à poutrelles": PoidsVolumique = 25
        Case "Semelle BA", "Semelle filante":          PoidsVolumique = 25
        Case "Semelle béton non armé":                 PoidsVolumique = 24
        Case "Semelle gros béton":                     PoidsVolumique = 22
        Case "Semelle maçonnerie de moellons":         PoidsVolumique = 23
        Case "Poutre bois", "Poteau bois":             PoidsVolumique = 6
        Case "Poutre métallique", "Poteau métallique": PoidsVolumique = 78.5
    End Select
End Function

' Poids volumique apparent (kN/m³) d'un mur, vides des blocs creux compris.
' Poids surfacique du mur = cette valeur × épaisseur (m).
Public Function PoidsVolumiqueMur(typeMur As String) As Double
    Select Case Replace(typeMur, SUFFIXE_MUR, "")
        Case "Agglos béton creux": PoidsVolumiqueMur = 9      ' 15 cm -> 1,35 kN/m²
        Case "Agglos béton plein": PoidsVolumiqueMur = 20     ' 20 cm -> 4,00 kN/m²
        Case "Béton banché":       PoidsVolumiqueMur = 25     ' 20 cm -> 5,00 kN/m²
        Case "Briques creuses":    PoidsVolumiqueMur = 9      ' 20 cm -> 1,80 kN/m²
        Case "Briques Monomur":    PoidsVolumiqueMur = 8      ' 30 cm -> 2,40 kN/m²
        Case "Briques pleines":    PoidsVolumiqueMur = 18     ' 21,5 cm -> 3,87 kN/m²
        Case "Pierre de taille":   PoidsVolumiqueMur = 22     ' 30 cm -> 6,60 kN/m²
    End Select
End Function

' Remplit les poids de la ligne selon l'élément choisi en B :
'   poutre / poteau -> poids volumique en C ; mur -> épaisseur E et poids surfacique D.
' dc : décalage de colonnes du tableau (0 pour le tableau d'origine, 12 × k pour la
' copie du mur k + 1, voir le module DuplicationMurs). Les formules sont écrites en
' références relatives (R1C1) pour rester justes dans les copies.
Public Sub MajLigne(ws As Worksheet, ligne As Long, Optional dc As Long = 0)
    Dim typeElement As String, texteNote As String

    typeElement = CStr(ws.Cells(ligne, 2 + dc).Value)
    If Left(typeElement, 7) = "Toiture" Then
        ' Toiture en pente : ligne « Poids surfacique de la toiture » juste en dessous,
        ' D = g / cos(pente de la désignation) (poids de la toiture choisie), G = l × D
        ' (kN/ml), l saisi en G ; toiture terrasse : cette ligne masquée, charge sur les
        ' lignes Revêtement et Plancher. Rien sur la ligne de titre.
        ws.Range(ws.Cells(ligne, 3 + dc), ws.Cells(ligne, 4 + dc)).ClearContents
        ws.Range(ws.Cells(ligne, 9 + dc), ws.Cells(ligne, 10 + dc)).ClearContents
        ws.Cells(ligne + 1, 3 + dc).ClearContents
        If ChargeToiture(typeElement) > 0 Then
            ws.Cells(ligne + 1, 4 + dc).Formula = "=" & _
                Replace(CStr(ChargeToiture(typeElement)), ",", ".") & "/COS(RADIANS(" & _
                PenteToiture(typeElement) & "))"
        Else
            ws.Cells(ligne + 1, 4 + dc).ClearContents
        End If
        ' G (kN/ml) en I : l x D (linéaire l en G ; b et h non utilisés)
        ws.Cells(ligne + 1, 9 + dc).FormulaR1C1 = _
            "=IF(RC[-7]="""","""",N(RC[-2])*(N(RC[-6])*N(RC[-3])+N(RC[-5])))"
        AfficherEtages ws                    ' poids de la toiture ou plancher de toiture affichés
    ElseIf Left(typeElement, 3) = "RDC" Then
        AfficherEtages ws                    ' sous-sols / vide sanitaire affichés ou non
    ElseIf EpaisseursMur(typeElement) <> "" Then
        MajEpaisseurMur ws, ligne, dc
    ElseIf Left(typeElement, 8) = "Plancher" Then
        MajPlancher ws, ligne, typeElement, dc
        ' Plancher : gmax = L x (gamma x ep + g'), L = profondeur e (colonne G), ep = h
        ' (colonne F) ; le revêtement (ligne au-dessus) ajoute g' x e
        ws.Cells(ligne, 9 + dc).FormulaR1C1 = _
            "=IF(RC[-7]="""","""",(N(RC[-6])*N(RC[-3])+N(RC[-5]))*N(RC[-2]))"
    ElseIf ChargeRevetement(typeElement) > 0 Then
        ws.Cells(ligne, 3 + dc).ClearContents
        ws.Cells(ligne, 4 + dc).Value = ChargeRevetement(typeElement)
        ' Revêtement : G = g' x l (linéaire l saisi, colonne G) ; b, h et n non utilisés
        ws.Cells(ligne, 9 + dc).FormulaR1C1 = _
            "=IF(RC[-7]="""","""",N(RC[-5])*N(RC[-2]))"
    ElseIf PoidsVolumique(typeElement) > 0 Then
        ws.Cells(ligne, 3 + dc).Value = PoidsVolumique(typeElement)
        ws.Cells(ligne, 4 + dc).ClearContents
        ' Poteau : fondation mixte : pas de G en kN/ml (I vide), G (kN) séparé en J =
        ' gamma x b x h x e x n ; semelle filante ou isolée : G calculé comme les autres
        ' éléments de l'étage (I = gamma x b x h, J en kN en semelle isolée) ; type de
        ' fondation en M1 (R1C13, absolu : vaut pour les copies)
        If Left(typeElement, 6) = "Poteau" Then ws.Cells(ligne, 9 + dc).FormulaR1C1 = _
            "=IF(R1C13=""Mixte"","""",IF(RC[-7]="""","""",RC[-6]*RC[-4]*RC[-3]+RC[-5]*RC[-4]))"
        ' Rappel sur l'épaisseur h d'une poutre (commentaire sur la cellule F)
        If Left(typeElement, 6) = "Poutre" Then
            ' Commentaire Excel (module CommentaireImage), pas de note
            texteNote = "Hauteur h de la poutre : si une dalle est présente, prendre " & _
                "h = hauteur totale de la poutre - épaisseur de la dalle " & _
                "(retombée seule), pour ne pas compter deux fois le béton de la dalle."
            On Error Resume Next
            Application.Run "CommentaireImage.CommentaireImage", ws.Cells(ligne, 6 + dc), texteNote
            If Err.Number <> 0 Then             ' module absent : commentaire moderne, sinon note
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
End Sub

' Poids du plancher selon son type ; la charge se calcule avec C × F + D (F = épaisseur).
Public Sub MajPlancher(ws As Worksheet, ligne As Long, typePlancher As String, _
        Optional dc As Long = 0)
    Select Case typePlancher
        Case "Plancher dalle pleine"            ' 25 × e
            ws.Cells(ligne, 3 + dc).Value = PoidsVolumique(typePlancher)
            ws.Cells(ligne, 4 + dc).ClearContents
        Case "Plancher à poutrelles"            ' 0,05 × 25 + (e - 0,05) × 11
            ws.Cells(ligne, 3 + dc).ClearContents
            ws.Cells(ligne, 4 + dc).FormulaR1C1 = "=IF(RC[2]="""",0,0.05*" & _
                PoidsVolumique(typePlancher) & "+(RC[2]-0.05)*11)"
        Case "Plancher bois traditionnel"       ' 1,5 kN/m²
            ws.Cells(ligne, 3 + dc).ClearContents
            ws.Cells(ligne, 4 + dc).Value = 1.5
    End Select
End Sub

' Met en E la liste des épaisseurs du mur choisi en B, et la première en mètres.
' Le poids surfacique D suit l'épaisseur E par formule (γ × E + 0,2 d'enduits et
' isolant) ; C est vidé pour ne pas compter le poids du mur deux fois.
' La hauteur h du mur se saisit en F. La charge G du mur tient compte du
' pourcentage d'ouvertures de son tableau (I1, T1, AE1...) : G = (100 - I1) / 100 × D × h.
Public Sub MajEpaisseurMur(ws As Worksheet, ligne As Long, Optional dc As Long = 0)
    Dim liste As String, typeMur As String

    typeMur = CStr(ws.Cells(ligne, 2 + dc).Value)
    liste = EpaisseursMur(typeMur)
    If liste = "" Then Exit Sub
    With ws.Cells(ligne, 5 + dc)            ' épaisseur en E
        .Validation.Delete
        .Validation.Add xlValidateList, xlValidAlertStop, , liste
        .Validation.ShowError = False       ' autre épaisseur saisissable à la main
        .Value = Val(liste) / 100           ' "15 cm" -> 0.15 m
        .NumberFormat = "0.000"
    End With
    ws.Cells(ligne, 6 + dc).Validation.Delete   ' F : hauteur h du mur, saisie libre
    ws.Cells(ligne, 3 + dc).ClearContents
    ws.Cells(ligne, 4 + dc).FormulaR1C1 = "=" & _
        Replace(CStr(PoidsVolumiqueMur(typeMur)), ",", ".") & "*RC[1]+" & _
        Replace(CStr(ENDUIT_ISOLANT), ",", ".")
    ' G (kN/ml, colonne I) = (100 - % d'ouvertures en ligne 1, colonne I du même
    ' tableau) / 100 × D × h
    ws.Cells(ligne, 9 + dc).FormulaR1C1 = "=IF(RC[-7]="""","""",(100-R1C)/100*RC[-5]*RC[-3])"
End Sub

' Affiche la toiture et les étages 1 à niveau (C1), masque les autres.
' RDC -> toiture seule ; 1 -> toiture + étage 1 ; ... ; 5 -> tout.
' Toiture en pente : ligne Charge (6) affichée ; toiture terrasse : lignes
' Revêtement et Plancher (7 et 8) affichées à la place. Selon le choix en B46 :
'   RDC     : ni plancher du RDC, ni sous-sol, ni vide sanitaire
'   RDC+1SS : revêtement et plancher du RDC (47-48) + sous-sol 1 (53-59, sans 54-55)
'   RDC+2SS : idem + revêtement et plancher du sous-sol 1 (54-55) + sous-sol 2 (60-64)
'   (RDC+VS supprimé : sous-sol 1 ou 2 renommable en vide sanitaire 1 ou 2)
' Appelée aussi automatiquement quand C1 change (voir CodeFeuille.txt).
Public Sub AfficherEtages(ws As Worksheet)
    Dim niveau As Long, rdc As String, terrasse As Boolean, nSS As Long, bloc As String
    Dim typeF As String, r As Long, k As Long, nb As Long, t As String, rFin As Long
    Dim cache As Boolean, numE As Long, revPl As Boolean

    ' Blocs repérés par leur titre (lignes insérées admises, voir InsererElement) :
    ' toiture, Étage n, RDC, Sous-sol / Vide sanitaire 1 et 2, ancien vide sanitaire,
    ' soubassement ; chaque bloc finit par sa ligne « Sous-total ».
    rFin = LigneMatrice(ws) - 1
    ws.Range(ws.Rows(5), ws.Rows(rFin)).Hidden = False
    terrasse = (CStr(ws.Range("B5").Value) = "Toiture terrasse")
    ' Niveau d'étage (C1) : RDC, RDC+1SS, RDC+2SS, R+1, R+1+1SS, ..., R+5+2SS
    rdc = CStr(ws.Range("C1").Value)
    nSS = 0
    If InStr(rdc, "+1SS") > 0 Then nSS = 1
    If InStr(rdc, "+2SS") > 0 Then nSS = 2
    niveau = 0
    If Left(rdc, 2) = "R+" Then niveau = Val(Mid(rdc, 3))   ' R+2+1SS -> 2 ; RDC -> 0
    typeF = CStr(ws.Range("M1").Value)
    nb = Val(ws.Range("G1").Value)
    If nb < 1 Then nb = 1

    For r = 5 To rFin
        t = CStr(ws.Range("B" & r).Value)
        If Left(t, 5) = "TOTAL" Then Exit For
        ' Titre de bloc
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
            bloc = "B"
        End If
        ' Bloc entier masqué (sous-total compris)
        Select Case bloc
            Case "E": cache = (numE > niveau)
            Case "S1": cache = (nSS < 1)
            Case "S2": cache = (nSS < 2)
            Case "V": cache = True        ' ancien bloc vide sanitaire (sous-sols renommables)
            Case Else: cache = False
        End Select
        ' Lignes Revêtement / Plancher : toiture terrasse seulement ; RDC si un niveau
        ' sous le RDC ; sous-sol 1 si deux niveaux sous le RDC
        revPl = (InStr("," & REVETEMENTS & ",", "," & t & ",") > 0 Or Left(t, 8) = "Plancher")
        If revPl Then
            If bloc = "T" And Not terrasse Then cache = True
            If bloc = "R" And nSS = 0 Then cache = True
            If bloc = "S1" And nSS < 2 Then cache = True
        End If
        If t = LIGNE_POIDS_TOITURE And terrasse Then cache = True
        ' Semelle filante : la semelle BA est nommée « Semelle filante » (et inversement
        ' pour les autres types de fondation), dans le tableau d'origine et ses copies
        If (typeF = "Semelle filante" And t = "Semelle BA") Or _
            (typeF <> "Semelle filante" And t = "Semelle filante") Then
            For k = 0 To nb - 1
                If CStr(ws.Cells(r, 2 + k * PAS_MUR).Value) = t Then _
                    ws.Cells(r, 2 + k * PAS_MUR).Value = IIf(t = "Semelle BA", "Semelle filante", "Semelle BA")
            Next k
            t = CStr(ws.Range("B" & r).Value)
        End If
        ' Semelle filante : poutres et poteaux masqués (la semelle reste affichée)
        If typeF = "Semelle filante" And (Left(t, 6) = "Poutre" Or Left(t, 6) = "Poteau") Then cache = True
        If cache Then ws.Rows(r).Hidden = True
        ' Cases e et n (colonnes G et H) à saisir selon le type de fondation (lignes
        ' d'élément : poids en C coloré)
        If ws.Range("C" & r).Interior.Pattern <> xlNone Then   ' C rempli (valeur calculée)
            For k = 0 To nb - 1
                With ws.Range(ws.Cells(r, 7 + k * PAS_MUR), ws.Cells(r, 8 + k * PAS_MUR))
                    If typeF = "Semelle isolée" Or (typeF = "Mixte" And Left(t, 6) = "Poteau") Then
                        .Interior.Color = COUL_SAISIE
                    ElseIf bloc = "B" And typeF = "Semelle filante" Then
                        ' semelle filante : profondeur e non utilisée pour la semelle filante et
                        ' les agglos du soubassement : sans couleur (blanche), comme les autres
                        ' cellules sans donnée
                        .Interior.Pattern = xlNone
                    ElseIf bloc = "B" Then       ' soubassement : profondeur e (vérification)
                        .Cells(1, 1).Interior.Color = COUL_SAISIE
                        .Cells(1, 2).Interior.Pattern = xlNone
                    Else
                        .Interior.Pattern = xlNone
                    End If
                End With
                ' Planchers (dalle) et revêtements : linéaire l (portée L de la dalle) à
                ' saisir, largeur b non utilisée (blanche) ; revêtement : h et n non utilisés
                If revPl Then
                    ws.Cells(r, 7 + k * PAS_MUR).Interior.Color = COUL_SAISIE
                    ws.Cells(r, 5 + k * PAS_MUR).Interior.Pattern = xlNone
                    If InStr("," & REVETEMENTS & ",", "," & t & ",") > 0 Then
                        ws.Cells(r, 6 + k * PAS_MUR).Interior.Pattern = xlNone
                        ws.Cells(r, 8 + k * PAS_MUR).Interior.Pattern = xlNone
                    End If
                End If
                ' Toiture en pente (poids surfacique) : linéaire l à saisir, b et h non
                ' utilisés (blancs)
                If t = LIGNE_POIDS_TOITURE Then
                    ws.Range(ws.Cells(r, 5 + k * PAS_MUR), ws.Cells(r, 6 + k * PAS_MUR)).Interior.Pattern = xlNone
                    ws.Cells(r, 7 + k * PAS_MUR).Interior.Color = COUL_SAISIE
                End If
            Next k
        End If
        If Left(t, 10) = "Sous-total" Then bloc = ""
    Next r
    ' Colonnes G (kN/ml) et G (kN) toujours affichées, quel que soit le type de fondation :
    ' la ligne 1 (% d'ouvertures en I1, libellé « Nombre de micropieux » en J1) ne change pas
    For k = 0 To nb - 1
        ws.Columns(9 + k * PAS_MUR).Hidden = False
        ws.Columns(10 + k * PAS_MUR).Hidden = False
    Next k
    FormulesSemelleIsolee ws                 ' G (kN) = G (kN/ml) x L de la poutre de l'étage
    AjusterCellules ws                       ' colonnes et lignes élargies là où un texte dépasse
    MasquerLignePoteaux ws                   ' ligne « G poteaux (kN) » masquée en semelle filante
End Sub

' Semelle isolée (M1) : charge G (kN, colonne J) de chaque élément d'un étage = G (kN/ml,
' colonne I) x longueur L de la poutre de cet étage (profondeur e, colonne G, de la
' 1re ligne « Poutre » du bloc) ; poteaux : formule propre (gamma x b x h x e x n)
' inchangée ; autres types de fondation : J vide (sauf poteaux). Formules en R1C1 :
' justes dans le tableau d'origine et dans ses copies (même ligne de poutre).
Public Sub FormulesSemelleIsolee(ws As Worksheet)
    Dim r As Long, r0 As Long, rFin As Long, rP As Long, i As Long, k As Long, nb As Long
    Dim t As String, titre As Boolean
    rFin = LigneMatrice(ws) - 1
    nb = Val(ws.Range("G1").Value)
    If nb < 1 Then nb = 1
    For r = 5 To rFin
        t = CStr(ws.Range("B" & r).Value)
        If Left(t, 5) = "TOTAL" Then Exit For
        titre = (Left(t, 7) = "Toiture" Or Left(t, 6) = "Étage " Or t = "RDC" Or Left(t, 8) = "Sous-sol" Or _
            Left(t, 14) = "Vide sanitaire" Or t = "Soubassement")
        If titre Then r0 = r
        If Left(t, 10) = "Sous-total" And r0 > 0 Then
            ' 1re poutre du bloc (titre r0 à sous-total r)
            rP = 0
            For i = r0 + 1 To r - 1
                If Left(CStr(ws.Range("B" & i).Value), 6) = "Poutre" Then rP = i: Exit For
            Next i
            For i = r0 + 1 To r - 1
                t = CStr(ws.Range("B" & i).Value)
                If t <> "" And Left(t, 6) <> "Poteau" Then
                    For k = 0 To nb - 1
                        ws.Cells(i, 10 + k * PAS_MUR).FormulaR1C1 = "=IF(RC[-8]="""","""",IF(R1C13=""Semelle " & _
                            "isolée""," & IIf(rP > 0, "N(RC[-1])*N(R" & rP & "C[-3])", "0") & ",""""))"
                    Next k
                End If
            Next i
            r0 = 0
        End If
    Next r
End Sub

' Cellules ajustées à leur texte : chaque colonne affichée est élargie si un texte
' dépasse (jamais rétrécie, 60 caractères au plus), puis chaque ligne affichée prend
' la hauteur de ses textes renvoyés à la ligne. Appelée à la fin de AfficherEtages.
Public Sub AjusterCellules(ws As Worksheet)
    Dim c As Range, ligne As Range, w As Double
    On Error Resume Next
    For Each c In ws.UsedRange.Columns
        If Not c.EntireColumn.Hidden Then
            w = c.ColumnWidth
            c.EntireColumn.AutoFit
            If c.ColumnWidth < w Then c.ColumnWidth = w
            If c.ColumnWidth > 60 Then c.ColumnWidth = 60
        End If
    Next c
    For Each ligne In ws.UsedRange.Rows
        If Not ligne.EntireRow.Hidden Then ligne.EntireRow.AutoFit
    Next ligne
    On Error GoTo 0
End Sub

' Insère une ligne d'élément dans le tableau de descente de charges, au-dessus de la
' ligne sélectionnée (dans un étage, entre son titre et son sous-total) : copie de la
' ligne au-dessus (formules, listes, couleurs), dans le tableau d'origine et dans les
' copies des murs (ligne entière). Le sous-total de l'étage et les totaux la comptent ;
' la matrice des micropieux descend d'une ligne. Désignation et dimensions à modifier.
Public Sub InsererElement()
    Dim ws As Worksheet, r As Long, t As String, tPrec As String
    Set ws = ActiveSheet
    r = ActiveCell.Row
    If r <= 5 Or r >= LigneMatrice(ws) - 1 Then
        MsgBox "Sélectionnez une ligne du tableau de descente de charges (dans un étage, sous " & _
            "son titre), puis relancez InsererElement.", vbExclamation
        Exit Sub
    End If
    t = CStr(ws.Range("B" & r).Value)
    tPrec = CStr(ws.Range("B" & r - 1).Value)
    If Left(tPrec, 10) = "Sous-total" Or Left(t, 5) = "TOTAL" Then
        MsgBox "La ligne doit être insérée dans un étage, entre son titre et son sous-total.", _
            vbExclamation
        Exit Sub
    End If
    Application.ScreenUpdating = False
    Application.EnableEvents = False
    ws.Rows(r).Insert Shift:=xlDown
    ws.Rows(r - 1).Copy Destination:=ws.Rows(r)
    ' titre d'étage copié (ligne juste sous le titre) : désignation à saisir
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
