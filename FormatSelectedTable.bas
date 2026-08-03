Attribute VB_Name = "FormatSelectedTable"

' ===================== PARAMÈTRES DE MISE EN FORME =====================
' Regroupez ici toutes les valeurs à adapter à votre charte graphique.
Const NOM_POLICE As String = "Calibri"              ' à personnaliser
Const TAILLE_POLICE_CORPS As Integer = 9            ' à personnaliser
Const TAILLE_POLICE_ENTETE As Integer = 10           ' à personnaliser
Const COULEUR_POLICE_CORPS As Long = 0               ' RGB(0,0,0) - à personnaliser
Const COULEUR_POLICE_ENTETE As Long = &HFFFFFF        ' RGB(255,255,255) - à personnaliser
Const COULEUR_FOND_ENTETE As Long = &H999900          ' RGB(0,153,153) - à personnaliser
Const COULEUR_BORDURE As Long = &HD9D9D9              ' RGB(217,217,217) - à personnaliser
Const EPAISSEUR_BORDURE As Long = 2                   ' wdLineWidth025pt - à personnaliser
' =========================================================================

Sub FormatSelectedTable()

    Dim tbl As Table
    Dim cel As Cell
    Dim hdrRow As Row
    
    ' Vérifie qu'un tableau est sélectionné
    If Not Selection.Information(wdWithInTable) Then
        MsgBox "Veuillez sélectionner un tableau.", vbExclamation
        Exit Sub
    End If
    
    Set tbl = Selection.Tables(1)
     
    ' 1. Mise en forme générale
    For Each cel In tbl.Range.Cells
        With cel.Range
            .Font.Name = NOM_POLICE                          ' à personnaliser
            .Font.Size = TAILLE_POLICE_CORPS                  ' à personnaliser
            .Font.Bold = False
            .Font.Color = COULEUR_POLICE_CORPS                ' à personnaliser
            .Shading.BackgroundPatternColor = wdColorAutomatic
            .ParagraphFormat.Alignment = wdAlignParagraphCenter
        End With
        cel.VerticalAlignment = wdCellAlignVerticalCenter
    Next cel
    
    ' 2. Ligne d'en-tête
    Set hdrRow = tbl.Rows(1)
    For Each cel In hdrRow.Cells
        With cel.Range
            .Font.Name = NOM_POLICE                          ' à personnaliser
            .Font.Size = TAILLE_POLICE_ENTETE                 ' à personnaliser
            .Font.Bold = True
            .Font.Color = COULEUR_POLICE_ENTETE               ' à personnaliser
            .Shading.BackgroundPatternColor = COULEUR_FOND_ENTETE ' à personnaliser
            .ParagraphFormat.Alignment = wdAlignParagraphCenter
        End With
        cel.VerticalAlignment = wdCellAlignVerticalCenter
    Next cel
    
    ' Répétition de la ligne d'en-tête
    hdrRow.HeadingFormat = True
    
    ' 3. Bordures
    With tbl.Borders
        .Enable = True
        .OutsideColor = COULEUR_BORDURE                       ' à personnaliser
        .InsideColor = COULEUR_BORDURE                        ' à personnaliser
        .OutsideLineWidth = EPAISSEUR_BORDURE                 ' à personnaliser
        .InsideLineWidth = EPAISSEUR_BORDURE                  ' à personnaliser
    End With
    
    ' 4. Ajustement automatique
    tbl.AutoFitBehavior wdAutoFitWindow
    
    MsgBox "Mise en forme appliquée au tableau sélectionné.", vbInformation
End Sub

' Fonction pour détecter les cellules fusionnées
Function HasMergedCells(tbl As Table) As Boolean
    Dim c As Cell
    For Each c In tbl.Range.Cells
        ' si la cellule occupe plus d'une colonne ou plus d'une ligne
        If c.Width > c.Column.Width Then
            HasMergedCells = True
            Exit Function
        End If
    Next c
    HasMergedCells = False
End Function
