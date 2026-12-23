Attribute VB_Name = "ChargePermanente"
Option Explicit
Private enRemplissage As Boolean           ' vrai pendant RemplirChargePermanente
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
'   B69 à B74 : Soubassement, Poteau, Semelle (liste par matériau), Semelle isolée
'               (fondation mixte seulement), Mur, Sous-total
'               (toujours affiché)
' Une liste de plus de 255 caractères (limite d'Excel, ex. toitures) est écrite sur
' la feuille masquée « Listes » et la liste déroulante y renvoie (voir AjouterListe).
' Revêtement (au-dessus de chaque plancher) : charge permanente du revêtement de sol,
' sa valeur en kN/m² est mise en D (poids surfacique), voir ChargeRevetement.
' Sa charge se calcule par G = poids surfacique D × largeur b (kN/ml).
' Plancher : poids surfacique D écrit directement selon le type choisi (épaisseur dans
' la désignation) : dalle pleine 10 à 30 cm : 25 x e ; poutrelles + hourdis 12+5, 13+4,
' 16+4, 20+5 : valeurs usuelles ; bois traditionnel : 1,5 kN/m² ; G = D x l
' Ligne 75 : TOTAL G = somme des sous-totaux (G10 + G17 + ... + G73). Le sous-total
' d'un étage masqué vaut 0 (SOUS.TOTAL ignore les lignes masquées).
' Pour un mur : le type et l'épaisseur se choisissent en B (« Agglos creux end+isol
' 20 cm »), la hauteur h du mur se saisit en F, et :
'   D = poids volumique × épaisseur + 0,2 si « end+isol » (0,2 kN/m² d'enduits et
'       d'isolant, voir ENDUIT_ISOLANT ; murs du soubassement sans enduit ni isolant)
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

' Charte GEOSKILLS : saisies en Vert Émeraude, valeurs calculées en blanc (module Charte)
' Planchers : dalle pleine selon l'épaisseur (poids surfacique 25 x e) et poutrelles +
' hourdis béton selon la composition (valeurs usuelles, à vérifier auprès du fabricant)
Private Const PLANCHERS As String = "Plancher dalle pleine 10 cm,Plancher dalle pleine 12 cm,Plancher dalle pleine 13 cm,Plancher dalle pleine 15 cm,Plancher dalle pleine 16 cm,Plancher dalle pleine 18 cm,Plancher dalle pleine 20 cm,Plancher dalle pleine 22 cm,Plancher dalle pleine 24 cm,Plancher dalle pleine 25 cm,Plancher dalle pleine 30 cm," & _
    "Plancher poutrelles hourdis 12+5,Plancher poutrelles hourdis 13+4,Plancher poutrelles hourdis 16+4,Plancher poutrelles hourdis 20+5,Plancher bois traditionnel"
Private Const POUTRES As String = "Poutre BA,Poutre bois,Poutre métallique,Non"   ' Non : pas de poutre sur ce mur
Private Const POTEAUX As String = "Poteau BA,Poteau bois,Poteau métallique,Non"   ' Non : pas de poteau sur ce mur
Private Const SEMELLES As String = "Semelle BA,Semelle filante,Semelle isolée,Semelle béton non armé,Semelle gros béton," & _
    "Semelle maçonnerie de moellons,Non"      ' Non : pas de semelle sur ce mur
Private Const REVETEMENTS As String = "Carrelage grès cérame,Dalles épaisses (marbre),Parquet traditionnel,Sols minces"
Private Const ENDUIT_ISOLANT As Double = 0.2   ' kN/m², enduits + isolant (ajouté aux murs)
' Murs : désignation = type + « end+isol » (enduits et isolant, 0,2 kN/m² ajoutés au
' poids surfacique) + épaisseur (« 20 cm »), une autre épaisseur peut être saisie à la main
' (ex. « Agglos creux end+isol 18 cm ») ; murs du soubassement : sans enduit ni isolant
Private Const SUFFIXE_MUR As String = " end+isol"
Private Const MURS As String = "Agglos creux end+isol 15 cm,Agglos creux end+isol 20 cm," & _
    "Agglos creux end+isol 22 cm,Agglos pleins end+isol 15 cm," & _
    "Agglos pleins end+isol 20 cm,Blocs à bancher end+isol 15 cm," & _
    "Blocs à bancher end+isol 20 cm,Blocs à bancher end+isol 25 cm," & _
    "Blocs à bancher end+isol 30 cm,Béton banché end+isol 15 cm," & _
    "Béton banché end+isol 20 cm,Béton banché end+isol 25 cm," & _
    "Béton banché end+isol 30 cm,Briques creuses end+isol 15 cm," & _
    "Briques creuses end+isol 20 cm,Briques creuses end+isol 25 cm," & _
    "Briques Monomur end+isol 30 cm,Briques Monomur end+isol 37 cm," & _
    "Briques pleines end+isol 10 cm,Briques pleines end+isol 22 cm," & _
    "Briques pleines end+isol 33 cm,Pierre de taille end+isol 30 cm," & _
    "Pierre de taille end+isol 40 cm,Pierre de taille end+isol 50 cm," & _
    "Pierre de taille end+isol 60 cm"
Private Const MURS_SOUB As String = "Agglos creux 15 cm,Agglos creux 20 cm,Agglos creux 22 cm,Agglos pleins 15 cm," & _
    "Agglos pleins 20 cm,Blocs à bancher 15 cm,Blocs à bancher 20 cm," & _
    "Blocs à bancher 25 cm,Blocs à bancher 30 cm,Béton banché 15 cm," & _
    "Béton banché 20 cm,Béton banché 25 cm,Béton banché 30 cm,Briques creuses 15 cm," & _
    "Briques creuses 20 cm,Briques creuses 25 cm,Briques Monomur 30 cm," & _
    "Briques Monomur 37 cm,Briques pleines 10 cm,Briques pleines 22 cm," & _
    "Briques pleines 33 cm,Pierre de taille 30 cm,Pierre de taille 40 cm," & _
    "Pierre de taille 50 cm,Pierre de taille 60 cm"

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
    Dim nomBloc As String, sousTotaux As String, k As Long, rPout As Long, rPot As Long, rSem As Long

    ' Tableau à la disposition actuelle (colonnes B à N, en-tête « Charge des poteaux
    ' G (kN) » en J) : sinon recréé d'abord ; ligne 1 (niveau d'étage, nombre de murs,
    ' nombre de micropieux...) toujours remise en place
    If Trim(CStr(ActiveSheet.Range("H4").Value)) <> "Nombre de poutres / poteaux" Or _
        InStr(1, CStr(ActiveSheet.Range("J3").Value), "G (kN)", vbTextCompare) = 0 Then
        CreerTableauChargesPermanentesComplet
    Else
        CreerLigneNiveau ActiveSheet
    End If
    EntetesCharges ActiveSheet               ' en-têtes I à P dans l'ordre actuel
    ' Lignes insérées (InsererElement) supprimées : le tableau est recréé à sa
    ' disposition standard (matrice des micropieux en ligne LIGNE_MATRICE)
    k = TrouverLigneMatrice(ActiveSheet)
    If k > LIGNE_MATRICE Then ActiveSheet.Range(ActiveSheet.Rows(5), ActiveSheet.Rows(4 + k - LIGNE_MATRICE)).Delete
    Application.ScreenUpdating = False       ' pas de scintillement pendant l'exécution
    enRemplissage = True                     ' pas de recalcul des couleurs à chaque ligne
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
            listes = Array("Soubassement", POTEAUX, SEMELLES, "Semelle isolée," & Replace(SEMELLES, ",Semelle isolée", ""), MURS_SOUB)
            nomBloc = "soubassement"
        Else
            listes = Array("Étage " & e, REVETEMENTS, PLANCHERS, POUTRES, POTEAUX, MURS)
            nomBloc = "étage " & e
        End If

        debut = r                            ' ligne de titre du bloc
        rPout = 0: rPot = 0: rSem = 0        ' lignes Poutre, Poteau et 1re semelle du bloc
        For i = 0 To UBound(listes)
            With ActiveSheet.Range("B" & r)
                .Validation.Delete
                ' Liste déroulante seulement s'il y a plusieurs choix
                If InStr(listes(i), ",") > 0 Then AjouterListe ActiveSheet.Range("B" & r), _
                    CStr(listes(i)), "Liste " & Split(listes(i), ",")(0)   ' une colonne par liste (planchers, murs...)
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
                    If listes(i) = POTEAUX Or listes(i) = POUTRES Then   ' b, h, l, n à saisir
                        .Range("G" & r & ":H" & r).Interior.Color = COUL_SAISIE
                        .Range("J" & r).Interior.Color = COUL_CALCUL
                    ElseIf e = -4 Then          ' soubassement : profondeur e de la semelle
                        .Range("G" & r).Interior.Color = COUL_SAISIE
                    End If
                End If
            End With
            If listes(i) = POUTRES Then rPout = r
            If listes(i) = POTEAUX Then rPot = r
            If listes(i) = SEMELLES And rSem = 0 Then rSem = r   ' soubassement : semelle filante / BA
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
            ' fondation mixte, poutre ou poteau présent sur ce mur : niveau compté en kN seulement
            ' (G (kN) colonne J), sous-total en kN/ml à 0
            If rPout > 0 Or rPot > 0 Then
                .Range("I" & r).Formula = "=IF(AND(Q$2=""Mixte""," & ExprPorteur(rPout, rPot, False) & _
                    "),0,SUBTOTAL(109,I" & debut & ":INDEX(I:I,ROW()-1)))"
            Else
                .Range("I" & r).Formula = "=SUBTOTAL(109,I" & debut & ":INDEX(I:I,ROW()-1))"
            End If
            .Range("J" & r).ClearContents       ' pas de sous-total des G (kN) par étage
            .Range("B" & r & ":Q" & r).Font.Bold = True
            .Range("B" & r).Font.Italic = True
            .Range("I" & r & ":Q" & r).Interior.Color = COUL_CALCUL   ' G, G (kN), q, Q, Q (kN), ΣQ, αn, αn × ΣQ, ΣQ (kN)
        End With
        sousTotaux = sousTotaux & ",I" & r
        r = r + 1
    Next e

    ' TOTAL G = somme des sous-totaux de tous les blocs
    With ActiveSheet
        .Range("B" & r).Value = "TOTAL (somme des sous-totaux)"
        .Range("I" & r).Formula = "=SUM(" & Mid(sousTotaux, 2) & ")"
        ' G (kN) : somme directe des lignes affichées (poteaux en fondation mixte, tous les
        ' éléments en semelle isolée)
        .Range("J" & r).Formula = "=SUBTOTAL(109,J5:INDEX(J:J,ROW()-1))"
        .Range("B" & r & ":Q" & r).Font.Bold = True
        .Range("I" & r & ":Q" & r).Interior.Color = COUL_CALCUL
    End With

    enRemplissage = False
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
    EpaisseursMur = ""                       ' épaisseur dans la désignation du mur (voir EstMur)
End Function

' Vrai si la désignation est un mur : type connu en tête et épaisseur « xx cm »
Public Function EstMur(nom As String) As Boolean
    EstMur = (NatureMur(nom) <> "" And EpaisseurMur(nom) > 0)
End Function

' Type de mur en tête de la désignation (« Agglos creux », « Blocs à bancher »...)
Public Function NatureMur(nom As String) As String
    Dim t As Variant
    For Each t In Array("Agglos creux", "Agglos pleins", "Blocs à bancher", "Béton banché", "Briques creuses", _
            "Briques Monomur", "Briques pleines", "Pierre de taille")
        If Left(nom, Len(t)) = t Then NatureMur = t: Exit Function
    Next t
End Function

' Épaisseur du mur (m) lue dans la désignation : nombre placé devant « cm »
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
        Case "Semelle BA", "Semelle filante", "Semelle isolée":       PoidsVolumique = 25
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
    Select Case NatureMur(typeMur)
        Case "Agglos creux":     PoidsVolumiqueMur = 9      ' 20 cm -> 1,80 kN/m²
        Case "Agglos pleins":    PoidsVolumiqueMur = 20     ' 20 cm -> 4,00 kN/m²
        Case "Blocs à bancher":  PoidsVolumiqueMur = 24     ' blocs remplis de béton : 20 cm -> 4,80 kN/m²
        Case "Béton banché":     PoidsVolumiqueMur = 25     ' 20 cm -> 5,00 kN/m²
        Case "Briques creuses":  PoidsVolumiqueMur = 9      ' 20 cm -> 1,80 kN/m²
        Case "Briques Monomur":  PoidsVolumiqueMur = 8      ' 30 cm -> 2,40 kN/m²
        Case "Briques pleines":  PoidsVolumiqueMur = 18     ' 22 cm -> 3,96 kN/m²
        Case "Pierre de taille": PoidsVolumiqueMur = 22     ' 30 cm -> 6,60 kN/m²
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
    If typeElement = "Non" Then
        ' Pas de poutre / poteau sur ce mur : aucune charge, cellules de saisie blanches
        ws.Range(ws.Cells(ligne, 3 + dc), ws.Cells(ligne, 4 + dc)).ClearContents
        ws.Cells(ligne, 9 + dc).ClearContents
        ws.Range(ws.Cells(ligne, 5 + dc), ws.Cells(ligne, 8 + dc)).Interior.Pattern = xlNone
        If Not enRemplissage Then FormulesSemelleIsolee ws             ' linéaire l des murs du niveau (blanc / vert)
        Exit Sub
    End If
    If Left(typeElement, 7) = "Toiture" Then
        ' Toiture en pente : ligne « Poids surfacique de la toiture » juste en dessous,
        ' D = g / cos(pente de la désignation) (poids de la toiture choisie), G = l × D
        ' (kN/ml), l saisi en G ; toiture terrasse : cette ligne masquée, charge sur les
        ' lignes Revêtement et Plancher. Rien sur la ligne de titre.
        ws.Range(ws.Cells(ligne, 3 + dc), ws.Cells(ligne, 4 + dc)).ClearContents
        ws.Range(ws.Cells(ligne, 9 + dc), ws.Cells(ligne, 11 + dc)).ClearContents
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
    ElseIf EstMur(typeElement) Then
        MajEpaisseurMur ws, ligne, dc
    ElseIf Left(typeElement, 8) = "Plancher" Then
        MajPlancher ws, ligne, typeElement, dc
        ' Plancher : gmax = l x g, l = linéaire (colonne G), g = poids surfacique du
        ' plancher choisi (D) ; le revêtement (ligne au-dessus) ajoute g' x l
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
        ' Poteau : fondation mixte : pas de G en kN/ml (I vide), G (kN) en O = gamma x b x h
        ' x l x n ; semelle filante ou isolée : G calculé comme les autres éléments
        ' (I = gamma x b x h) ; type de fondation en M1 (R1C13, absolu : vaut pour les copies)
        If Left(typeElement, 6) = "Poteau" Then ws.Cells(ligne, 9 + dc).FormulaR1C1 = _
            "=IF(R2C[8]=""Mixte"","""",IF(RC[-7]="""","""",RC[-6]*RC[-4]*RC[-3]+RC[-5]*RC[-4]))"
        ' Poutre / poteau / semelle (de nouveau choisi après « Non ») : G (kN/ml) et
        ' couleurs des saisies
        If Left(typeElement, 7) = "Semelle" Then _
            ws.Cells(ligne, 9 + dc).FormulaR1C1 = "=IF(RC[-7]="""","""",RC[-6]*RC[-4]*RC[-3]+RC[-5]*RC[-4])"
        ' Poutre : fondation mixte : pas de G en kN/ml (charge en G (kN), comme les poteaux)
        If Left(typeElement, 6) = "Poutre" Then ws.Cells(ligne, 9 + dc).FormulaR1C1 = _
            "=IF(R2C[8]=""Mixte"","""",IF(RC[-7]="""","""",RC[-6]*RC[-4]*RC[-3]+RC[-5]*RC[-4]))"
        If typeElement = "Semelle isolée" Then
            ws.Range(ws.Cells(ligne, 5 + dc), ws.Cells(ligne, 8 + dc)).Interior.Color = COUL_SAISIE
        ElseIf Left(typeElement, 7) = "Semelle" Then
            ' b et h à saisir ; l (profondeur, vérification) seulement hors filante et mixte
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
            ws.Range(ws.Cells(ligne, 7 + dc), ws.Cells(ligne, 8 + dc)).Interior.Color = COUL_SAISIE   ' l et n
        End If
        ' Semelle isolée en fondation mixte : charge ponctuelle G (kN) en J (gamma x b x h x
        ' l x n, voir FormulesSemelleIsolee), pas de G en kN/ml
        If typeElement = "Semelle isolée" Then ws.Cells(ligne, 9 + dc).FormulaR1C1 = _
            "=IF(R2C[8]=""Mixte"","""",IF(RC[-7]="""","""",RC[-6]*RC[-4]*RC[-3]))"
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
    ' Règles du niveau (poteau, poutre, linéaire des murs, G (kN/ml) vide si poteau)
    If Not enRemplissage Then FormulesSemelleIsolee ws
End Sub

' Poids surfacique du plancher choisi, écrit directement en D (C vidé) : dalle pleine
' 25 x e (e lue dans la désignation), poutrelles + hourdis béton (valeurs usuelles),
' plancher bois 1,5 kN/m²
Public Sub MajPlancher(ws As Worksheet, ligne As Long, typePlancher As String, _
        Optional dc As Long = 0)
    ws.Cells(ligne, 3 + dc).ClearContents
    ws.Cells(ligne, 4 + dc).Value = PoidsPlancher(typePlancher)
End Sub

' Poids surfacique (kN/m²) d'un plancher d'après sa désignation
Public Function PoidsPlancher(nom As String) As Double
    If InStr(1, nom, "dalle pleine", vbTextCompare) > 0 Then
        PoidsPlancher = 25 * EpaisseurMur(nom)          ' béton armé 25 kN/m3 x épaisseur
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

' Mur : poids surfacique D = poids volumique x épaisseur de la désignation (+ 0,2 kN/m²
' d'enduits et d'isolant si « end+isol ») ; C et E (largeur) vidés : non utilisés. La
' hauteur h du mur se saisit en F. La charge G du mur tient compte du pourcentage
' d'ouvertures de son tableau (I1, T1, AE1...) : G = (100 - I1) / 100 x D x h.
Public Sub MajEpaisseurMur(ws As Worksheet, ligne As Long, Optional dc As Long = 0)
    Dim typeMur As String, e As Double
    typeMur = CStr(ws.Cells(ligne, 2 + dc).Value)
    e = EpaisseurMur(typeMur)
    If e <= 0 Then Exit Sub
    ws.Cells(ligne, 5 + dc).Validation.Delete
    ws.Cells(ligne, 5 + dc).ClearContents
    ws.Cells(ligne, 6 + dc).Validation.Delete   ' F : hauteur h du mur, saisie libre
    ws.Cells(ligne, 3 + dc).ClearContents
    ws.Cells(ligne, 4 + dc).Formula = "=" & Replace(CStr(PoidsVolumiqueMur(typeMur)), ",", ".") & "*" & _
        Replace(CStr(e), ",", ".") & IIf(InStr(1, typeMur, SUFFIXE_MUR, vbTextCompare) > 0, "+" & _
        Replace(CStr(ENDUIT_ISOLANT), ",", "."), "")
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
    Dim cache As Boolean, numE As Long, revPl As Boolean, nSem As Long, sem As Boolean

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
    nb = NbTableaux(ws)

    For r = 5 To rFin
        t = TypeLigne(ws, r)                 ' « Non » (pas de poutre / poteau) : type de la liste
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
            bloc = "B": nSem = 0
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
        ' Fondation mixte : 1re semelle du soubassement nommée « Semelle filante », 2e ligne
        ' « Semelle isolée » (masquée pour les autres types de fondation)
        sem = (bloc = "B" And Left(t, 7) = "Semelle")
        If sem Then
            nSem = nSem + 1
            If nSem = 1 And (t = "Semelle BA" Or t = "Semelle filante" Or t = "Semelle isolée") Then
                For k = 0 To nb - 1
                    If Left(CStr(ws.Cells(r, 2 + k * PAS_MUR).Value), 7) = "Semelle" Then _
                        ws.Cells(r, 2 + k * PAS_MUR).Value = IIf(typeF = "Semelle isolée", "Semelle isolée", "Semelle filante")
                Next k
                t = TypeLigne(ws, r)
            End If
            If nSem = 2 And typeF <> "Mixte" Then cache = True
        ElseIf (typeF = "Semelle filante" And t = "Semelle BA") Or _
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
                    If Left(t, 6) = "Poutre" Or Left(t, 6) = "Poteau" Or t = "Semelle isolée" Then
                        ' poutres, poteaux et semelles isolées : b, h, l et n à saisir (G en kN
                        ' calculé), quel que soit le type de fondation
                        .Interior.Color = COUL_SAISIE
                        ws.Range(ws.Cells(r, 5 + k * PAS_MUR), ws.Cells(r, 6 + k * PAS_MUR)).Interior.Color = COUL_SAISIE
                    ElseIf sem And TypeTableau(ws, k * PAS_MUR) = "Mixte" Then
                        ' fondation mixte : semelles filante et isolée, seules la largeur b et
                        ' la hauteur h sont saisies (l et n blancs)
                        .Interior.Pattern = xlNone
                        ws.Range(ws.Cells(r, 5 + k * PAS_MUR), ws.Cells(r, 6 + k * PAS_MUR)).Interior.Color = COUL_SAISIE
                    ElseIf TypeTableau(ws, k * PAS_MUR) = "Semelle isolée" Or (typeF = "Mixte" And Left(t, 6) = "Poteau") Then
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
                ' Murs : largeur b non utilisée (épaisseur dans la désignation) ; planchers :
                ' hauteur h non utilisée (épaisseur dans la désignation)
                If EstMur(t) Then ws.Cells(r, 5 + k * PAS_MUR).Interior.Pattern = xlNone
                If Left(t, 8) = "Plancher" Then ws.Cells(r, 6 + k * PAS_MUR).Interior.Pattern = xlNone
                ' Nombre n (H) : seulement sur les lignes Poutre, Poteau et Semelle isolée
                If Left(t, 6) = "Poutre" Or Left(t, 6) = "Poteau" Or t = "Semelle isolée" Then
                    ws.Cells(r, 8 + k * PAS_MUR).Interior.Color = COUL_SAISIE
                Else
                    ws.Cells(r, 8 + k * PAS_MUR).Interior.Pattern = xlNone
                    ws.Cells(r, 8 + k * PAS_MUR).ClearContents
                End If
                ' Toiture en pente (poids surfacique) : linéaire l à saisir, b et h non
                ' utilisés (blancs)
                If t = LIGNE_POIDS_TOITURE Then
                    ws.Range(ws.Cells(r, 5 + k * PAS_MUR), ws.Cells(r, 6 + k * PAS_MUR)).Interior.Pattern = xlNone
                    ws.Cells(r, 7 + k * PAS_MUR).Interior.Color = COUL_SAISIE
                End If
                ' « Non » (pas de poutre / poteau sur ce mur) : cellules de saisie blanches
                If CStr(ws.Cells(r, 2 + k * PAS_MUR).Value) = "Non" Then _
                    ws.Range(ws.Cells(r, 5 + k * PAS_MUR), ws.Cells(r, 8 + k * PAS_MUR)).Interior.Pattern = xlNone
            Next k
        End If
        ' Semelles (filante, BA...) sauf isolée : nombre n (colonne H) non utilisé, blanc et
        ' vide quel que soit le type de fondation, sur chaque mur
        If Left(t, 7) = "Semelle" And t <> "Semelle isolée" Then
            For k = 0 To nb - 1
                ws.Cells(r, 8 + k * PAS_MUR).Interior.Pattern = xlNone
                ws.Cells(r, 8 + k * PAS_MUR).ClearContents
            Next k
        End If
        If Left(t, 10) = "Sous-total" Then bloc = ""
    Next r
    ' Colonnes G (kN/ml) et q toujours affichées ; G (kN) et Q (kN) (J et M) affichées en
    ' semelle isolée et en fondation mixte, masquées en semelle filante
    For k = 0 To nb - 1
        ws.Columns(9 + k * PAS_MUR).Hidden = False
        ws.Columns(11 + k * PAS_MUR).Hidden = False
        ws.Columns(10 + k * PAS_MUR).Hidden = False   ' G (kN) : toujours affiché
        ws.Columns(13 + k * PAS_MUR).Hidden = (typeF = "Semelle filante")   ' Q (kN)
        ws.Columns(17 + k * PAS_MUR).Hidden = (typeF = "Semelle filante")   ' ΣQ (kN)
        ' Nombre de poutres / poteaux (H) retiré : colonne masquée et vidée (n = 1)
        ws.Range(ws.Cells(5, 8 + k * PAS_MUR), ws.Cells(rFin, 8 + k * PAS_MUR)).ClearContents
        ws.Columns(8 + k * PAS_MUR).Hidden = True
    Next k
    LibellesNombre ws                        ' nombre de murs / poteaux (ligne 1)
    NumeroterTableaux ws, nb                 ' titres Mur / Poteau et type de chaque tableau (Q2)
    FormulesSemelleIsolee ws                 ' G (kN) des éléments (semelle isolée) et des poteaux
    AjusterCellules ws                       ' colonnes et lignes élargies là où un texte dépasse
    MasquerLignePoteaux ws                   ' ligne « G poteaux (kN) » affichée en fondation mixte
End Sub

' Semelle isolée (M1) : charge G (kN, colonne J) de chaque élément d'un étage = G (kN/ml,
' colonne I) x longueur L de la poutre de cet étage (profondeur e, colonne G, de la
' 1re ligne « Poutre » du bloc) ; poteaux : formule propre (gamma x b x h x e x n)
' inchangée ; autres types de fondation : J vide (sauf poteaux). Formules en R1C1 :
' justes dans le tableau d'origine et dans ses copies (même ligne de poutre).
Public Sub FormulesSemelleIsolee(ws As Worksheet)
    ' Colonne J, G (kN) : poteaux (semelle isolée et mixte) = gamma x b x h x l x n ;
    ' autres éléments (semelle isolée) = G (kN/ml) x l de la 1re poutre du bloc ; vide
    ' en semelle filante (R1C13 : type de fondation en M1, absolu pour les copies)
    Dim r As Long, r0 As Long, rFin As Long, rP As Long, i As Long, k As Long, nb As Long
    Dim t As String, titre As Boolean, rPo As Long, porteur As Boolean, typeF As String, rM As Long, rA As Long
    Dim soub As Boolean, rS As Long, fJ As String, revPl As Boolean, fI As String, toit As Boolean
    rFin = LigneMatrice(ws) - 1
    typeF = CStr(ws.Range("M1").Value)
    nb = NbTableaux(ws)
    For r = 5 To rFin
        t = TypeLigne(ws, r)
        If Left(t, 5) = "TOTAL" Then Exit For
        titre = (Left(t, 7) = "Toiture" Or Left(t, 6) = "Étage " Or t = "RDC" Or Left(t, 8) = "Sous-sol" Or _
            Left(t, 14) = "Vide sanitaire" Or t = "Soubassement")
        If titre Then r0 = r
        If Left(t, 10) = "Sous-total" And r0 > 0 Then
            ' 1re poutre du bloc (titre r0 à sous-total r)
            rP = 0
            For i = r0 + 1 To r - 1
                If Left(TypeLigne(ws, i), 6) = "Poutre" Then rP = i: Exit For
            Next i
            rPo = 0                          ' 1er poteau du bloc
            For i = r0 + 1 To r - 1
                If Left(TypeLigne(ws, i), 6) = "Poteau" Then rPo = i: Exit For
            Next i
            ' ligne porteuse avec le poteau : la poutre ; au soubassement, le poteau seul
            ' (poteau « Non » : aucune charge en kN au soubassement, semelle comprise) ;
            ' rS : 1re semelle du soubassement
            soub = (CStr(ws.Range("B" & r0).Value) = "Soubassement")
            toit = (Left(CStr(ws.Range("B" & r0).Value), 7) = "Toiture")
            rA = rP: rS = 0
            If soub Then
                rA = 0
                For i = r0 + 1 To r - 1
                    If Left(TypeLigne(ws, i), 7) = "Semelle" Then rS = i: Exit For
                Next i
            End If
            rM = 0                           ' 1er mur du bloc
            For i = r0 + 1 To r - 1
                If EstMur(CStr(ws.Range("B" & i).Value)) Then rM = i: Exit For
            Next i
            ' Linéaire l des murs : vert si la poutre ou le poteau du niveau existe sur ce
            ' mur (pas « Non » pour les deux ; au soubassement : semelle ou poteau), blanc sinon ;
            ' toujours blanc en semelle filante
            For k = 0 To nb - 1
                porteur = False
                If rA > 0 Then porteur = (CStr(ws.Cells(rA, 2 + k * PAS_MUR).Value) <> "Non")
                If rPo > 0 And Not porteur Then porteur = (CStr(ws.Cells(rPo, 2 + k * PAS_MUR).Value) <> "Non")
                If typeF = "Semelle filante" Then porteur = False
                For i = r0 + 1 To r - 1
                    If EstMur(CStr(ws.Cells(i, 2 + k * PAS_MUR).Value)) Then
                        ' soubassement : poteau et semelle à « Non » sur ce mur -> G (kN/ml) des
                        ' murs vide
                        If soub And (rS > 0 Or rPo > 0) Then _
                            ws.Cells(i, 9 + k * PAS_MUR).FormulaR1C1 = "=IF(OR(RC[-7]="""",NOT(" & _
                            ExprPorteur(rS, rPo, True, -7) & ")),"""",(100-R1C)/100*RC[-5]*RC[-3])"
                        If porteur Then
                            ws.Cells(i, 7 + k * PAS_MUR).Interior.Color = COUL_SAISIE
                        Else
                            ws.Cells(i, 7 + k * PAS_MUR).Interior.Pattern = xlNone
                        End If
                    End If
                Next i
            Next k
            ' (anciennes mises en forme « G (kN/ml) masquée » retirées)
            For k = 0 To nb - 1
                ws.Range(ws.Cells(r0 + 1, 9 + k * PAS_MUR), ws.Cells(r, 9 + k * PAS_MUR)).FormatConditions.Delete
            Next k
            For i = r0 + 1 To r - 1
                t = TypeLigne(ws, i)
                revPl = (InStr("," & REVETEMENTS & ",", "," & t & ",") > 0 Or Left(t, 8) = "Plancher")
                For k = 0 To nb - 1
                    fJ = ""
                    If Left(t, 6) = "Poutre" Or Left(t, 6) = "Poteau" Or t = "Semelle isolée" Then
                        ' poutres, poteaux et semelles isolées : G (kN) = gamma x b x h x l x n,
                        ' quel que soit le type de fondation (vide pour « Non »)
                        fJ = "IF(OR(RC[-8]="""",RC[-8]=""Non""),""""," & _
                            "N(RC[-7])*N(RC[-5])*N(RC[-4])*N(RC[-3])*IF(RC[-2]="""",1,N(RC[-2])))"
                    ElseIf t <> "" Then
                        ' revêtements et planchers : x l de la poutre seulement ;
                        ' autres éléments : G (kN) = G (kN/ml) x l de la 1re poutre du niveau, en
                        ' semelle isolée, et en mixte sur les murs dont la poutre existe (pas « Non »)
                        If rA > 0 Or rPo > 0 Then
                            ' semelle isolée, ou mixte avec poutre ou poteau sur ce mur : G (kN/ml) x
                            ' linéaire (murs : leur propre l uniquement, jamais celui de la poutre)
                            fJ = "IF(RC[-8]="""","""",IF(OR(R2C[7]=""Semelle " & _
                                "isolée"",AND(R2C[7]=""Mixte""," & ExprPorteur(rA, rPo, True) & "))," & _
                                "N(RC[-1])*" & IIf(EstMur(t), "N(RC[-3])", _
                                IIf(revPl, IIf(rP > 0, "N(R" & rP & "C[-3])", "0"), ExprLongueur(rP, rM, True))) & ",""""))"
                        Else
                            fJ = "IF(RC[-8]="""","""",IF(R2C[7]=""Semelle isolée"",0,""""))"
                        End If
                    Else
                        fJ = ""
                    End If
                    ' soubassement, poteau « Non » sur ce mur : aucune charge en kN (poteau,
                    ' semelles, murs)
                    If fJ <> "" And soub And rPo > 0 Then fJ = "IF(NOT(" & ExprPorteur(0, rPo, True) & "),""""," & fJ & ")"
                    ' Toiture (hors poutre) : pas de G en kN/ml (sauf semelle filante), G (kN) =
                    ' G x linéaire de la poutre de la toiture (ligne en dessous)
                    If toit And fJ <> "" And Left(t, 6) <> "Poutre" Then _
                        fJ = "IF(RC[-8]="""","""",IF(R1C13=""Semelle filante"","""",N(RC[-1])*" & _
                        IIf(rP > 0, "N(R" & rP & "C[-3])", "0") & "))"
                    ' Poteau présent sur ce mur (hors semelle filante) : G (kN/ml) vide ; G (kN)
                    ' refait le calcul de G (kN/ml) (formule recopiée, décalée d'une colonne)
                    fI = ""
                    If ws.Cells(i, 9 + k * PAS_MUR).HasFormula Then fI = FormuleSansPoteau(ws.Cells(i, 9 + k * PAS_MUR).FormulaR1C1)
                    If toit And fI <> "" And Left(t, 6) <> "Poutre" Then
                        ws.Cells(i, 9 + k * PAS_MUR).FormulaR1C1 = "=IF(AND(R1C13<>""Semelle filante"",TRUE),""""," & fI & ")"
                        If fJ <> "" Then fJ = Replace(fJ, "N(RC[-1])", "N(" & DecalerR1C1(fI, -1) & ")")
                    ElseIf rPo > 0 And fI <> "" Then
                        ws.Cells(i, 9 + k * PAS_MUR).FormulaR1C1 = "=IF(AND(R1C13<>""Semelle filante"",R" & rPo & _
                            "C[-7]<>""Non"",R" & rPo & "C[-7]<>""""),""""," & fI & ")"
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

' Cellules ajustées à leur texte : chaque colonne affichée est élargie si un texte
' dépasse (jamais rétrécie, 60 caractères au plus), puis chaque ligne affichée prend
' la hauteur de ses textes renvoyés à la ligne. Appelée à la fin de AfficherEtages.
Public Sub AjusterCellules(ws As Worksheet)
    Dim c As Range, vis As Range, w() As Double, k As Long
    On Error Resume Next
    ' Largeurs actuelles, puis un seul AutoFit des colonnes affichées (au lieu d'un par
    ' colonne) : jamais rétrécies, 60 caractères au plus
    ReDim w(1 To ws.UsedRange.Columns.Count)
    For k = 1 To ws.UsedRange.Columns.Count
        w(k) = ws.UsedRange.Columns(k).ColumnWidth
    Next k
    Set vis = ws.UsedRange.SpecialCells(xlCellTypeVisible)
    If Not vis Is Nothing Then
        vis.EntireColumn.AutoFit
        vis.EntireRow.AutoFit                ' hauteurs des lignes affichées, en une fois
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

' En-têtes des colonnes de charges (lignes 3-4, I à P), dans l'ordre actuel : G (kN/ml),
' G (kN), q, Q (kN/ml), Q (kN), ΣQ, αn, αn x ΣQ (réécrits même si le tableau a été créé
' par une ancienne version du module TableauChargesPermanentesComplet)
Public Sub EntetesCharges(ws As Worksheet)
    Dim t As Variant, c As Long
    t = Array("Charges permanentes G (kN/ml)", "Charge permanente G (kN)", _
        "Charge d'exploitation q (kN/m²)", "Charge d'exploitation Q (kN/ml)", _
        "Charge d'exploitation Q (kN)", ChrW(931) & "Q (kN/ml)", ChrW(945) & "n", _
        ChrW(945) & "n × " & ChrW(931) & "Q (kN/ml)", ChrW(931) & "Q (kN)")
    For c = 0 To 8
        With ws.Cells(3, 9 + c)
            If Not .MergeCells Then ws.Range(ws.Cells(3, 9 + c), ws.Cells(4, 9 + c)).Merge
            .MergeArea.Cells(1, 1).Value = t(c)
        End With
    Next c
    ws.Range("H4").Value = "Nombre de poutres / poteaux"
End Sub

' Désignation de la ligne r (colonne B) ; « Non » (pas de poutre / poteau / semelle sur
' le 1er mur) : 1er choix de la liste déroulante (Poutre BA, Poteau BA, Semelle BA,
' Semelle isolée), pour garder le type de la ligne (affichage, formules des autres murs)
Public Function TypeLigne(ws As Worksheet, r As Long) As String
    Dim f As String
    TypeLigne = CStr(ws.Range("B" & r).Value)
    If TypeLigne <> "Non" Then Exit Function
    On Error Resume Next
    f = ws.Range("B" & r).Validation.Formula1
    On Error GoTo 0
    If f <> "" And Left(f, 1) <> "=" Then TypeLigne = Split(f, ",")(0)   ' liste écrite en clair
End Function

' Formule « poutre ou poteau présent sur ce mur » (désignation ni vide ni « Non ») pour
' les lignes rP (poutre) et rPo (poteau) ; enR1C1 : références R1C1 depuis la colonne J
' (G (kN)), sinon A1 (colonne B)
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

' Formule du linéaire de référence d'un niveau : l de la poutre (rP) si elle existe sur ce
' mur, sinon l du 1er mur (rM) ; enR1C1 : depuis la colonne J, sinon A1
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

' Formule R1C1 de G (kN/ml) sans le « = » ni la condition « poteau présent » ajoutée par
' FormulesSemelleIsolee : =IF(AND(R1C13<>"Semelle filante",R..C[-7]<>"Non",
' R..C[-7]<>""),"",formule) -> formule
Public Function FormuleSansPoteau(ByVal f As String) As String
    Dim p As Long
    f = Mid(f, 2)
    If Left(f, 32) = "IF(AND(R1C13<>""Semelle filante""," Then
        p = InStr(f, "),"""",")
        If p > 0 Then f = Mid(f, p + 5, Len(f) - p - 5)
    End If
    FormuleSansPoteau = f
End Function

' Formule R1C1 recopiée dans la colonne voisine : décalages relatifs de colonne C[n]
' augmentés de dc (C seul = même colonne -> C[dc]) ; colonnes absolues, textes entre
' guillemets et noms de fonctions inchangés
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
            ' ligne : R, Rn ou R[n]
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
                    res = res & Mid(f, i, k - i)       ' colonne absolue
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

' Ligne 1 : « Entrez le nombre de murs » (F1, G1), ou « de poteaux » en semelle isolée ;
' fondation mixte : « Entrez le nombre de poteaux » en O1, valeur en P1 (masqués sinon)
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
        ws.Range("P1").NumberFormat = ";;;"  ' valeur gardée, cachée hors fondation mixte
    End If
End Sub
