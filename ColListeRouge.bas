Attribute VB_Name = "ColListeRouge"
Sub ColCellListeRouge()
    Dim tbl As Table
    Dim colonne As Range
    Dim cellule As Cell
    Dim texte As String
    
    ' Vérifier si la sélection est dans un tableau
    If Selection.Information(wdWithInTable) Then
        Set tbl = Selection.Tables(1)
        
        ' Déterminer la colonne sélectionnée
        Set colonne = Selection.Cells(1).Range
        Dim numColonne As Integer
        numColonne = colonne.Cells(1).ColumnIndex
        
        ' Parcourir toutes les cellules de la colonne sélectionnée
        For Each cellule In tbl.Columns(numColonne).Cells
            ' Obtenir le texte de la cellule (sans les marques de paragraphe)
            texte = Replace(cellule.Range.Text, Chr(13) & Chr(7), "")
            texte = Trim(texte)
            
            ' Appliquer la couleur de remplissage selon le texte
            Select Case UCase(texte)
                Case "CR"
                    cellule.Shading.BackgroundPatternColor = RGB(&H5A, &H1A, &H63)
                Case "EN"
                    cellule.Shading.BackgroundPatternColor = RGB(&HD3, &H0, &H1B)
                Case "VU"
                    cellule.Shading.BackgroundPatternColor = RGB(&HFB, &HBF, &H0)
                Case "NT"
                    cellule.Shading.BackgroundPatternColor = RGB(&HFF, &HED, &H0)
                Case Else
                    ' Ne rien faire si le texte ne correspond pas
            End Select
        Next cellule
        
        MsgBox "Coloration terminée pour la colonne " & numColonne & " !", vbInformation
    Else
        MsgBox "Veuillez sélectionner une cellule dans un tableau.", vbExclamation
    End If
End Sub
