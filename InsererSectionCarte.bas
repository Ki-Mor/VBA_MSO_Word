Attribute VB_Name = "InsererSectionCarte"
Sub InsererSectionCarte()

    Dim secRapport As Section
    Dim secCarte As Section
    Dim secRetour As Section

    ' Section du rapport courant (A3 - 2 colonnes)
    Set secRapport = Selection.Sections(1)

    ' --- Saut de section AVANT la carte ---
    Selection.InsertBreak Type:=wdSectionBreakNextPage
    Set secCarte = Selection.Sections(1)

    ' Mise en page de la section carte
    With secCarte.PageSetup
        .TextColumns.SetCount NumColumns:=1
    End With

    ' En-tête / pied de page identiques
    secCarte.headers(wdHeaderFooterPrimary).LinkToPrevious = True
    secCarte.Footers(wdHeaderFooterPrimary).LinkToPrevious = True

    ' Numérotation continue
    secCarte.Footers(wdHeaderFooterPrimary).PageNumbers.RestartNumberingAtSection = False

    ' Centrer le contenu
    Selection.ParagraphFormat.Alignment = wdAlignParagraphCenter

    ' --- Saut de section APRÈS la carte ---
    Selection.InsertBreak Type:=wdSectionBreakNextPage
    Set secRetour = Selection.Sections(1)

    ' Retour au format du rapport (2 colonnes)
    With secRetour.PageSetup
        .TextColumns.SetCount NumColumns:=2
    End With

    ' En-tête / pied de page identiques
    secRetour.headers(wdHeaderFooterPrimary).LinkToPrevious = True
    secRetour.Footers(wdHeaderFooterPrimary).LinkToPrevious = True

    ' Numérotation continue
    secRetour.Footers(wdHeaderFooterPrimary).PageNumbers.RestartNumberingAtSection = False

    ' Revenir dans la section carte pour coller l'image
    secCarte.Range.Select

End Sub
