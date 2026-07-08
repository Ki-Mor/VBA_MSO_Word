Attribute VB_Name = "FormatLatin"
Sub MettreTermesLatinsEnItalique()
    ' Déclare les variables
    Dim objRange As Range
    
    ' Définit les options de recherche/remplacement
    With Selection.Find
        .ClearFormatting ' Efface tout formatage précédent de la recherche
        .Replacement.ClearFormatting ' Efface tout formatage précédent du remplacement
        .Text = "\(([A-Z][a-z]@ [a-z]@)\)" ' L'expression de recherche (caractères génériques)
        .Replacement.Text = "(\1)" ' Le texte de remplacement
        .Forward = True
        .Wrap = wdFindContinue
        .Format = True ' IMPORTANT : Pour que l'application de formatage fonctionne
        .MatchCase = False
        .MatchWholeWord = False
        .MatchWildcards = True ' Active les caractères génériques
        .MatchSoundsLike = False
        .MatchAllWordForms = False
        
        ' Applique le formatage Italique au groupe capturé (\1)
        ' Ce formatage est appliqué au texte de remplacement
        .Replacement.Font.Italic = True
        
        ' Exécute la fonction de remplacement
        .Execute Replace:=wdReplaceAll
    End With
    
    ' Affiche un message de confirmation
    MsgBox "Le remplacement pour mettre les termes latins en italique a été effectué (aux conditions qu'ils soient entre parenthèse et commencent bien par une majuscule).", vbInformation
End Sub
