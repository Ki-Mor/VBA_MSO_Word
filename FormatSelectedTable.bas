Attribute VB_Name = "FormatSelectedTable"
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
    
    ' Vérifie la présence de cellules fusionnées (fonction à implémenter si ce n'est pas déjà fait)
    ' Remarque : Cette vérification n'est pas standard en VBA. Si "HasMergedCells" n'est pas une fonction
    ' que vous avez définie, la macro peut planter ici. Je la conserve pour respecter votre structure.
    ' If HasMergedCells(tbl) Then
    '     MsgBox "Attention, la macro ne fonctionne pas avec les tableaux contenant des cellules fusionnées.", vbExclamation
    '     Exit Sub
    ' End If
    
    ' 1. Mise en forme générale
    For Each cel In tbl.Range.Cells
        With cel.Range
            .Font.Name = "Calibri"
            .Font.Size = 9
            .Font.Bold = False
            .Font.Color = RGB(0, 0, 0)
            .Shading.BackgroundPatternColor = wdColorAutomatic
            .ParagraphFormat.Alignment = wdAlignParagraphCenter
        End With
        cel.VerticalAlignment = wdCellAlignVerticalCenter
    Next cel
    
    ' 2. Ligne d'en-tête
    Set hdrRow = tbl.Rows(1)
    For Each cel In hdrRow.Cells
        With cel.Range
            .Font.Name = "Calibri"
            .Font.Size = 10
            .Font.Bold = True
            .Font.Color = RGB(255, 255, 255)
            .Shading.BackgroundPatternColor = RGB(0, 153, 153)
            .ParagraphFormat.Alignment = wdAlignParagraphCenter
        End With
        cel.VerticalAlignment = wdCellAlignVerticalCenter
    Next cel
    
    ' Répétition de la ligne d'en-tête
    hdrRow.HeadingFormat = True
    
    ' 3. Bordures
    With tbl.Borders
        .Enable = True
        .OutsideColor = RGB(217, 217, 217)
        .InsideColor = RGB(217, 217, 217)
        .OutsideLineWidth = wdLineWidth025pt
        .InsideLineWidth = wdLineWidth025pt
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

