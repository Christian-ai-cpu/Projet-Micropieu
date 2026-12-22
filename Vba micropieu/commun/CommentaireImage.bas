Attribute VB_Name = "CommentaireImage"
Option Explicit
' Couleurs de la charte graphique GEOSKILLS (Bleu Nuit, Bleu Foncé, Bleu Océan, Vert Émeraude ; module Charte)
Private Const COUL_TITRE As Long = 5898259         ' RGB(19, 0, 90) : Bleu Nuit (charte GEOSKILLS)

' Module « Commentaires » : les explications des cellules sont des commentaires Excel
' (commentaires modernes, avec fil de discussion) et non des notes.
'   CommentaireImage c, texte : crée le commentaire de la cellule c (ancienne note ou
'     ancien commentaire de la cellule supprimés) ; Excel sans commentaires modernes
'     (avant Microsoft 365) : note en image (texte noir sur fond blanc, cadre Bleu Nuit,
'     police CheGuevara Text Sans), sinon note texte mise en forme ;
'   ConvertirNotesEnCommentaires : remplace toutes les notes du classeur (toutes les
'     feuilles, toutes les cellules) par des commentaires ; à lancer sur un classeur
'     créé avant ce changement.
' Utilisé par les modules CalculFondation, VerificationStructurelle, ChargePermanente
' (Application.Run « CommentaireImage »).

Private Const LARGEUR As Double = 320          ' largeur de l'image (points)
Private Const TAILLE_POLICE As Double = 10

Public Sub CommentaireImage(c As Range, texte As String)
    SupprimerCommentaire c
    ' Commentaire moderne (appel par CallByName : le code compile aussi sur un Excel
    ' qui ne le connaît pas)
    On Error Resume Next
    CallByName c, "AddCommentThreaded", VbMethod, texte
    If Err.Number = 0 Then Exit Sub
    Err.Clear
    On Error GoTo 0
    NoteImage c, texte                        ' Excel sans commentaires modernes : note
End Sub

' Supprime la note et le commentaire moderne éventuels de la cellule c
Public Sub SupprimerCommentaire(c As Range)
    Dim ct As Object
    On Error Resume Next
    c.ClearComments
    Set ct = CallByName(c, "CommentThreaded", VbGet)
    If Not ct Is Nothing Then ct.Delete
    On Error GoTo 0
End Sub

' Note en image (Excel sans commentaires modernes), à défaut note texte mise en forme
Private Sub NoteImage(c As Range, texte As String)
    Dim co As ChartObject, tb As Shape, f As String, h As Double, n As Long, i As Long
    Dim lignes As Variant, ecran As Boolean
    c.ClearComments
    c.AddComment ""
    On Error GoTo Texte
    ecran = Application.ScreenUpdating
    ' Hauteur estimée : environ 55 caractères par ligne pour 320 points en Calibri 10
    lignes = Split(texte, vbLf)
    For i = 0 To UBound(lignes)
        n = n + Application.WorksheetFunction.Max(1, Application.WorksheetFunction.RoundUp(Len(lignes(i)) / 55, 0))
    Next i
    h = n * TAILLE_POLICE * 1.35 + 14
    ' Image : graphique temporaire (fond blanc, cadre Bleu Nuit) contenant une zone de texte
    Set co = c.Worksheet.ChartObjects.Add(0, 0, LARGEUR, h)
    With co.Chart
        .ChartArea.Format.Fill.Visible = msoTrue
        .ChartArea.Format.Fill.Solid
        .ChartArea.Format.Fill.ForeColor.RGB = RGB(255, 255, 255)
        .ChartArea.Format.Line.Visible = msoTrue
        .ChartArea.Format.Line.ForeColor.RGB = COUL_TITRE
        .ChartArea.Format.Line.Weight = 1.5
        Set tb = .Shapes.AddTextbox(msoTextOrientationHorizontal, 3, 3, LARGEUR - 6, h - 6)
    End With
    With tb
        .Line.Visible = msoFalse
        .Fill.Visible = msoFalse
        With .TextFrame2
            .WordWrap = msoTrue
            .MarginLeft = 5
            .MarginRight = 5
            .MarginTop = 4
            .MarginBottom = 4
            .TextRange.Text = texte
            .TextRange.Font.Name = "CheGuevara Text Sans"
            .TextRange.Font.Size = TAILLE_POLICE
            .TextRange.Font.Fill.ForeColor.RGB = RGB(0, 0, 0)
        End With
    End With
    f = Environ("TEMP") & Application.PathSeparator & "commentaire_" & Format(Now, "hhnnss") & "_" & _
        Int(Rnd() * 1000000) & ".png"
    co.Chart.Export Filename:=f, FilterName:="PNG"
    co.Delete
    Set co = Nothing
    ' Image posée comme fond du commentaire, à sa taille
    With c.Comment.Shape
        .Fill.UserPicture f
        .Line.Visible = msoFalse
        .Width = LARGEUR
        .Height = h
    End With
    c.Comment.Shape.AlternativeText = texte     ' texte conservé (accessibilité, recherche)
    Kill f
    Application.ScreenUpdating = ecran
    Exit Sub
Texte:
    ' Échec de l'image : commentaire texte lisible (fond blanc, cadre Bleu Nuit, CheGuevara Text Sans 10)
    On Error Resume Next
    If Not co Is Nothing Then co.Delete
    If f <> "" Then Kill f
    c.ClearComments
    c.AddComment texte
    With c.Comment.Shape
        .Fill.Solid
        .Fill.ForeColor.RGB = RGB(255, 255, 255)
        .Line.ForeColor.RGB = COUL_TITRE
        .Line.Weight = 1.5
        .TextFrame.Characters.Font.Name = "CheGuevara Text Sans"
        .TextFrame.Characters.Font.Size = TAILLE_POLICE
        .TextFrame.Characters.Font.Bold = False
        .TextFrame.AutoSize = True
    End With
    Application.ScreenUpdating = ecran
End Sub

' Remplace toutes les notes du classeur actif (toutes les feuilles) par des commentaires ;
' une note en image reprend son texte conservé (texte de remplacement de sa forme)
Public Sub ConvertirNotesEnCommentaires()
    Dim ws As Worksheet, cm As Comment, cellules As Collection, textes As Collection, i As Long
    Dim t As String
    Application.ScreenUpdating = False
    For Each ws In ActiveWorkbook.Worksheets
        Set cellules = New Collection
        Set textes = New Collection
        For Each cm In ws.Comments
            t = cm.Text
            If Trim(t) = "" Then t = cm.Shape.AlternativeText
            If Trim(t) <> "" Then
                cellules.Add cm.Parent
                textes.Add t
            End If
        Next cm
        For i = 1 To cellules.Count
            CommentaireImage cellules(i), CStr(textes(i))
        Next i
    Next ws
    Application.ScreenUpdating = True
End Sub
