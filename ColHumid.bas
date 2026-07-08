Attribute VB_Name = "ColHumid"
Sub ColHumid()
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
        
        ' Couleur #D2E8FF
        Dim couleur As Long
        couleur = RGB(&HD2, &HE8, &HFF)
        
        ' Parcourir toutes les cellules de la colonne sélectionnée
        For Each cellule In tbl.Columns(numColonne).Cells
            ' Obtenir le texte de la cellule
            texte = cellule.Range.Text
            ' Supprimer les caractères de contrôle
            texte = Replace(texte, Chr(13), "")
            texte = Replace(texte, Chr(7), "")
            texte = Replace(texte, Chr(10), "")
            texte = Trim(texte)
            
            ' Vérifier si le texte contient "H." (insensible à la casse)
            If InStr(1, texte, "H.", vbTextCompare) > 0 Then
                cellule.Shading.BackgroundPatternColor = couleur
            Else
                ' Optionnel : réinitialiser la couleur si pas "H."
                ' cellule.Shading.BackgroundPatternColor = wdColorAutomatic
            End If
        Next cellule
        
        MsgBox "Coloration des cellules 'H.' terminée !", vbInformation
    Else
        MsgBox "Veuillez sélectionner une cellule dans un tableau.", vbExclamation
    End If
End Sub
