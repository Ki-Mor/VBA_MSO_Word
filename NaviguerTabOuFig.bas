Attribute VB_Name = "SwitchTabOrPic"
' ============================================
' MACROS POUR LES TABLEAUX
' ============================================

Sub AllerAuTableauSuivant()
    Dim rngSearch As Range
    
    ' Définir la plage de recherche à partir de la position actuelle
    Set rngSearch = Selection.Range
    
    With rngSearch.Find
        .ClearFormatting
        .Text = "Tableau"
        .Forward = True
        .Wrap = wdFindStop
        .Style = ActiveDocument.Styles("Légende") ' Limiter au style Légende
        .MatchCase = True ' Optionnel : pour ne trouver que "Tableau" avec majuscule
        
        If .Execute Then
            ' Placer le curseur APRES le mot "Tableau"
            rngSearch.Collapse Direction:=wdCollapseEnd
            rngSearch.Select
            
            ' Centrer la vue à l'écran
            ActiveWindow.ScrollIntoView Selection.Range, True
        Else
            MsgBox "Aucun autre tableau trouvé.", vbInformation
        End If
    End With
End Sub

Sub AllerAuTableauPrecedent()
    Dim rngSearch As Range
    
    ' Définir la plage de recherche à partir de la position actuelle
    Set rngSearch = Selection.Range
    
    With rngSearch.Find
        .ClearFormatting
        .Text = "Tableau"
        .Forward = False
        .Wrap = wdFindStop
        .Style = ActiveDocument.Styles("Légende") ' Limiter au style Légende
        .MatchCase = True ' Optionnel : pour ne trouver que "Tableau" avec majuscule
        
        If .Execute Then
            ' Placer le curseur APRES le mot "Tableau"
            rngSearch.Collapse Direction:=wdCollapseEnd
            rngSearch.Select
            
            ' Centrer la vue à l'écran
            ActiveWindow.ScrollIntoView Selection.Range, True
        Else
            MsgBox "Aucun tableau précédent trouvé.", vbInformation
        End If
    End With
End Sub

' ============================================
' MACROS POUR LES FIGURES
' ============================================

Sub AllerAFigureSuivant()
    Dim rngSearch As Range
    
    ' Définir la plage de recherche à partir de la position actuelle
    Set rngSearch = Selection.Range
    
    With rngSearch.Find
        .ClearFormatting
        .Text = "Figure"
        .Forward = True
        .Wrap = wdFindStop
        .Style = ActiveDocument.Styles("Légende") ' Limiter au style Légende
        .MatchCase = True ' Optionnel : pour ne trouver que "Figure" avec majuscule
        
        If .Execute Then
            ' Placer le curseur APRES le mot "Figure"
            rngSearch.Collapse Direction:=wdCollapseEnd
            rngSearch.Select
            
            ' Centrer la vue à l'écran
            ActiveWindow.ScrollIntoView Selection.Range, True
        Else
            MsgBox "Aucune autre figure trouvée.", vbInformation
        End If
    End With
End Sub

Sub AllerAFigurePrecedent()
    Dim rngSearch As Range
    
    ' Définir la plage de recherche à partir de la position actuelle
    Set rngSearch = Selection.Range
    
    With rngSearch.Find
        .ClearFormatting
        .Text = "Figure"
        .Forward = False
        .Wrap = wdFindStop
        .Style = ActiveDocument.Styles("Légende") ' Limiter au style Légende
        .MatchCase = True ' Optionnel : pour ne trouver que "Figure" avec majuscule
        
        If .Execute Then
            ' Placer le curseur APRES le mot "Figure"
            rngSearch.Collapse Direction:=wdCollapseEnd
            rngSearch.Select
            
            ' Centrer la vue à l'écran
            ActiveWindow.ScrollIntoView Selection.Range, True
        Else
            MsgBox "Aucune figure précédente trouvée.", vbInformation
        End If
    End With
End Sub

' ============================================
' MACRO POUR NAVIGUER VERS UN TABLEAU SPECIFIQUE
' ============================================

Sub AllerAuTableauSpecifique()
    Dim listeTableaux As Collection
    Dim i As Integer
    Dim listeTexte As String
    Dim choix As String
    Dim numTableau As Integer
    Dim trouve As Boolean
    
    ' Collecter tous les tableaux
    Set listeTableaux = CollecterElements("Tableau")
    
    If listeTableaux.Count = 0 Then
        MsgBox "Aucun tableau trouvé dans le document.", vbInformation
        Exit Sub
    End If
    
    ' Afficher la liste avec UserForm
    UserFormListe.Show "Tableaux", listeTableaux
    
    ' Récupérer le choix de l'utilisateur
    choix = UserFormListe.GetChoix
    
    If choix = "" Then
        Exit Sub
    End If
    
    ' Extraire le numéro du choix
    numTableau = ExtraireNumero(choix)
    
    If numTableau > 0 Then
        ' Rechercher et naviguer vers le tableau spécifique
        NaviguerVersElement("Tableau", numTableau, listeTableaux)
    End If
End Sub

' ============================================
' MACRO POUR NAVIGUER VERS UNE FIGURE SPECIFIQUE
' ============================================

Sub AllerAFigureSpecifique()
    Dim listeFigures As Collection
    Dim choix As String
    Dim numFigure As Integer
    
    ' Collecter toutes les figures
    Set listeFigures = CollecterElements("Figure")
    
    If listeFigures.Count = 0 Then
        MsgBox "Aucune figure trouvée dans le document.", vbInformation
        Exit Sub
    End If
    
    ' Afficher la liste avec UserForm
    UserFormListe.Show "Figures", listeFigures
    
    ' Récupérer le choix de l'utilisateur
    choix = UserFormListe.GetChoix
    
    If choix = "" Then
        Exit Sub
    End If
    
    ' Extraire le numéro du choix
    numFigure = ExtraireNumero(choix)
    
    If numFigure > 0 Then
        ' Rechercher et naviguer vers la figure spécifique
        NaviguerVersElement("Figure", numFigure, listeFigures)
    End If
End Sub

' ============================================
' FONCTIONS AUXILIAIRES
' ============================================

Function CollecterElements(typeElement As String) As Collection
    Dim col As New Collection
    Dim rngSearch As Range
    Dim legende As String
    Dim num As Integer
    
    Set rngSearch = ActiveDocument.Range
    
    With rngSearch.Find
        .ClearFormatting
        .Text = typeElement & " *"
        .Forward = True
        .Wrap = wdFindStop
        .Style = ActiveDocument.Styles("Légende")
        .MatchWildcards = True ' Permet d'utiliser * comme joker
        
        Do While .Execute
            ' Extraire la légende complète
            legende = Trim(rngSearch.Text)
            
            ' Ajouter à la collection
            col.Add legende
            
            ' Continuer la recherche
            rngSearch.Collapse wdCollapseEnd
        Loop
    End With
    
    Set CollecterElements = col
End Function

Sub NaviguerVersElement(typeElement As String, numElement As Integer, listeElements As Collection)
    Dim rngSearch As Range
    Dim i As Integer
    Dim pattern As String
    
    Set rngSearch = ActiveDocument.Range
    
    ' Construire le pattern de recherche
    pattern = typeElement & " " & CStr(numElement)
    
    With rngSearch.Find
        .ClearFormatting
        .Text = pattern & "*"
        .Forward = True
        .Wrap = wdFindStop
        .Style = ActiveDocument.Styles("Légende")
        .MatchWildcards = True
        
        If .Execute Then
            ' Placer le curseur après l'élément
            rngSearch.Collapse wdCollapseEnd
            rngSearch.Select
            
            ' Centrer la vue
            ActiveWindow.ScrollIntoView Selection.Range, True
            
            ' Message de confirmation
            MsgBox typeElement & " " & numElement & " sélectionné.", vbInformation
        Else
            MsgBox typeElement & " " & numElement & " non trouvé.", vbExclamation
        End If
    End With
End Function

Function ExtraireNumero(texte As String) As Integer
    Dim mots() As String
    Dim i As Integer
    Dim num As String
    
    ' Séparer par espace
    mots = Split(texte, " ")
    
    ' Le numéro devrait être le deuxième mot
    If UBound(mots) >= 1 Then
        ' Nettoyer le numéro (enlever les points, etc.)
        num = mots(1)
        num = Replace(num, ".", "")
        num = Replace(num, ":", "")
        num = Replace(num, "-", "")
        
        ' Convertir en entier
        If IsNumeric(num) Then
            ExtraireNumero = CInt(num)
        Else
            ExtraireNumero = 0
        End If
    Else
        ExtraireNumero = 0
    End If
End Function
