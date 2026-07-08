Attribute VB_Name = "ColEnjeux"
Sub ColEnjeux()
    Dim tbl As Table
    Dim cellule As Cell
    Dim texte As String
    
    If Not Selection.Information(wdWithInTable) Then
        MsgBox "Placez le curseur dans un tableau", vbExclamation
        Exit Sub
    End If
    
    Set tbl = Selection.Tables(1)
    
    For Each cellule In tbl.Columns(Selection.Cells(1).ColumnIndex).Cells
        texte = LCase(cellule.Range.Text)
        texte = Replace(texte, "é", "e")
        texte = Replace(texte, "è", "e")
        texte = Replace(texte, "ê", "e")
        texte = Replace(texte, "ë", "e")
        
        ' Solution : utiliser des expressions régulières ou une logique simple
        ' Vérifier d'abord "très fort" et "très faible" avec des conditions explicites
        
        If InStr(texte, "tres fort") > 0 Or InStr(texte, "critique") > 0 Then
            cellule.Shading.BackgroundPatternColor = RGB(&H5A, &H1A, &H63)
            cellule.Range.Font.Color = RGB(255, 255, 255)
            
        ElseIf InStr(texte, "fort") > 0 And InStr(texte, "tres fort") = 0 Then
            cellule.Shading.BackgroundPatternColor = RGB(&HD3, 0, &H1B)
            cellule.Range.Font.Color = RGB(255, 255, 255)
            
        ElseIf InStr(texte, "moyen") > 0 Then
            cellule.Shading.BackgroundPatternColor = RGB(&HFB, &HBF, &H0)
            cellule.Range.Font.Color = RGB(0, 0, 0)
            
        ElseIf InStr(texte, "tres faible") > 0 Or InStr(texte, "nul") > 0 Then
            cellule.Shading.BackgroundPatternColor = RGB(&HFB, &HF2, &HCA)
            cellule.Range.Font.Color = RGB(0, 0, 0)
            
        ElseIf InStr(texte, "faible") > 0 And InStr(texte, "tres faible") = 0 Then
            cellule.Shading.BackgroundPatternColor = RGB(&HFF, &HED, &H0)
            cellule.Range.Font.Color = RGB(0, 0, 0)
        End If
    Next cellule
    
End Sub
