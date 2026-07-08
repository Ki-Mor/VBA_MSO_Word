Attribute VB_Name = "ColEUNIS"
Sub ColCellEUNIS()
    Dim tbl As Table
    Dim colonne As Range
    Dim cellule As Cell
    Dim texte As String
    Dim premierCar As String
    Dim couleur As Long
    Dim alpha As Long ' Pour la transparence
    
    ' Niveau de transparence (50% = 127 sur 255)
    Const TRANSPARENCE As Long = 127
    
    ' Vérifier si la sélection est dans un tableau
    If Selection.Information(wdWithInTable) Then
        Set tbl = Selection.Tables(1)
        
        ' Déterminer la colonne sélectionnée
        Set colonne = Selection.Cells(1).Range
        Dim numColonne As Integer
        numColonne = colonne.Cells(1).ColumnIndex
        
        ' Parcourir toutes les cellules de la colonne sélectionnée
        For Each cellule In tbl.Columns(numColonne).Cells
            ' Obtenir le texte de la cellule
            texte = cellule.Range.Text
            ' Supprimer les caractères de contrôle
            texte = Replace(texte, Chr(13), "")
            texte = Replace(texte, Chr(7), "")
            texte = Replace(texte, Chr(10), "")
            texte = Replace(texte, Chr(160), " ")
            texte = Trim(texte)
            
            ' Extraire le premier caractère si le texte n'est pas vide
            If Len(texte) > 0 Then
                premierCar = UCase(Left(texte, 1))
                
                ' Déterminer la couleur selon le premier caractère
                Select Case premierCar
                    Case "A": couleur = RGB(&H7, &H59, &HDE)
                    Case "B": couleur = RGB(&H2, &HFF, &HEA)
                    Case "C": couleur = RGB(&H7B, &H86, &HD0)
                    Case "D": couleur = RGB(&H0, &HEE, &H5B)
                    Case "E": couleur = RGB(&HDC, &H89, &H15)
                    Case "F": couleur = RGB(&H93, &H17, &HD6)
                    Case "G": couleur = RGB(&H1E, &H50, &H8)
                    Case "H": couleur = RGB(&H8F, &H8F, &H8F)
                    Case "I": couleur = RGB(&HFA, &HFA, &H0)
                    Case "J": couleur = RGB(&H0, &H0, &H0)
                    Case "X": couleur = RGB(&HE5, &H83, &HB1)
                    Case Else: couleur = -1 ' Pas de couleur définie
                End Select
                
                ' Appliquer la couleur si trouvée
                If couleur <> -1 Then
                    ' Dans Word, on ne peut pas appliquer directement la transparence
                    ' On utilise une technique avec mélange de couleur
                    Dim R As Integer, G As Integer, B As Integer
                    R = (couleur Mod 256)
                    G = ((couleur \ 256) Mod 256)
                    B = (couleur \ 65536)
                    
                    ' Calculer la couleur avec 50% de blanc pour simuler la transparence
                    R = R * 0.5 + 255 * 0.5
                    G = G * 0.5 + 255 * 0.5
                    B = B * 0.5 + 255 * 0.5
                    
                    cellule.Shading.BackgroundPatternColor = RGB(R, G, B)
                End If
            End If
        Next cellule
        
        MsgBox "Coloration selon premier caractère EUNIS terminée !", vbInformation
    Else
        MsgBox "Veuillez sélectionner une cellule dans un tableau.", vbExclamation
    End If
End Sub
