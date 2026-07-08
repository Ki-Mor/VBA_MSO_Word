Attribute VB_Name = "Habitats"
Sub GenererFichesHabitats()
    Dim xlApp As Object, xlBook As Object, xlSheet As Object, fd As Object
    Dim chemin As String, i As Integer, cc As ContentControl, rngCible As Range, toc As TableOfContents

    ' 1. Sélection du fichier
    Set fd = Application.fileDialog(3)
    With fd
        .Title = "Sélectionnez le fichier Excel": .Filters.Clear: .Filters.Add "Excel", "*.xlsx; *.xlsm"
        If .Show = -1 Then chemin = .SelectedItems(1) Else Exit Sub
    End With

    ' 2. Vérification des signets
    If Not ActiveDocument.Bookmarks.Exists("ZoneResultat") Or Not ActiveDocument.Bookmarks.Exists("BlocModele") Then
        MsgBox "Erreur : Signets 'ZoneResultat' ou 'BlocModele' introuvables.": Exit Sub
    End If

    ' 3. Nettoyage propre de la zone (maintien du signet)
    Set rngCible = ActiveDocument.Bookmarks("ZoneResultat").Range
    rngCible.Text = ""
    ActiveDocument.Bookmarks.Add "ZoneResultat", rngCible

    ' 4. Connexion Excel
    Set xlApp = CreateObject("Excel.Application")
    Set xlBook = xlApp.Workbooks.Open(chemin, ReadOnly:=True)
    Set xlSheet = xlBook.Sheets(1)

    ' 5. Boucle de génération
    i = 2
    Do While xlSheet.Cells(i, 1).Value <> ""
        ' Positionnement à la fin de la zone de résultat
        Set rngCible = ActiveDocument.Bookmarks("ZoneResultat").Range
        rngCible.Collapse 0 ' wdCollapseEnd
        
        ' Insertion du modèle
        rngCible.FormattedText = ActiveDocument.Bookmarks("BlocModele").Range.FormattedText
        rngCible.Font.Hidden = False
        
        ' Remplissage des contrôles dans la nouvelle fiche uniquement
        For Each cc In rngCible.ContentControls
            Select Case cc.Title
                Case "Nom": cc.Range.Text = xlSheet.Cells(i, 1).Text
                Case "EUNIS": cc.Range.Text = xlSheet.Cells(i, 2).Text
                Case "Corine": cc.Range.Text = xlSheet.Cells(i, 3).Text
                Case "N2000": cc.Range.Text = xlSheet.Cells(i, 4).Text
                Case "Surface": cc.Range.Text = xlSheet.Cells(i, 5).Text
                Case "Enjeu": cc.Range.Text = xlSheet.Cells(i, 6).Text
                Case "Description": cc.Range.Text = xlSheet.Cells(i, 7).Text
            End Select
        Next cc
        
        ' Extension du signet ZoneResultat pour inclure la nouvelle fiche
        Set rngCible = ActiveDocument.Bookmarks("ZoneResultat").Range
        rngCible.End = ActiveDocument.Content.End ' Ajuste la fin
        ActiveDocument.Bookmarks.Add "ZoneResultat", rngCible
        
        i = i + 1
    Loop

    ' 6. Finalisation
    xlBook.Close False: xlApp.Quit
    For Each toc In ActiveDocument.TablesOfContents: toc.Update: Next toc
End Sub

Sub MajLiensRelatifs()
    Dim alink As Field, chemin As String
    chemin = Replace(ThisDocument.path & "\Habitats.xlsx", "\", "\\")
    
    For Each alink In ThisDocument.Fields
        If alink.Type = wdFieldLink Then
            ' Met à jour le chemin vers le nouveau répertoire
            alink.code.Text = Replace(alink.code.Text, alink.code.Characters(21).Text, chemin) ' Ciblage simplifié du chemin
            alink.Update
        End If
    Next alink
    MsgBox "Liaisons mises à jour vers le dossier local !", vbInformation
End Sub
