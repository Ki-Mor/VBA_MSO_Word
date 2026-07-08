Attribute VB_Name = "ExportToPDF"
Sub ExportToPDF_WithOption()
    Dim doc As Document
    Dim fileDialog As fileDialog
    Dim pdfPath As String
    Dim openAfterExport As Boolean

    Set doc = ActiveDocument

    ' --- Affichage du formulaire avec la case à cocher ---
    frmExportPDF.chkOpenAfterExport.Value = True ' Par défaut cochée
    frmExportPDF.Show

    ' Vérifie si l'utilisateur a annulé
    If frmExportPDF.Tag <> "OK" Then
        Unload frmExportPDF
        MsgBox "Exportation annulée.", vbExclamation
        Exit Sub
    End If

    openAfterExport = frmExportPDF.chkOpenAfterExport.Value
    Unload frmExportPDF

    ' --- Boîte de dialogue "Enregistrer sous" ---
    Set fileDialog = Application.fileDialog(msoFileDialogSaveAs)

    With fileDialog
        .Title = "Enregistrer le document en PDF"
        .InitialFileName = doc.Path & "\" & Left(doc.Name, InStrRev(doc.Name, ".") - 1) & ".pdf"

        If .Show <> -1 Then
            MsgBox "Exportation annulée.", vbExclamation
            Exit Sub
        End If

        pdfPath = .SelectedItems(1)

        If LCase(Right(pdfPath, 4)) <> ".pdf" Then
            pdfPath = pdfPath & ".pdf"
        End If
    End With

    ' --- Supprimer marques de révision ---
    doc.ShowRevisions = False
    doc.PrintRevisions = False
    doc.TrackRevisions = False

    ' --- Mettre à jour tous les champs avant export (équivalent Ctrl+A puis F9) ---
    Call UpdateAllFields(doc)

    ' --- Exporter en PDF avec signets ---
    doc.ExportAsFixedFormat _
        OutputFileName:=pdfPath, _
        ExportFormat:=wdExportFormatPDF, _
        openAfterExport:=openAfterExport, _
        OptimizeFor:=wdExportOptimizeForPrint, _
        Range:=wdExportAllDocument, _
        Item:=wdExportDocumentContent, _
        IncludeDocProps:=True, _
        KeepIRM:=True, _
        CreateBookmarks:=wdExportCreateHeadingBookmarks, _
        DocStructureTags:=True, _
        BitmapMissingFonts:=True, _
        UseISO19005_1:=False

    MsgBox "Le document a été exporté avec succès en PDF : " & vbCrLf & pdfPath, vbInformation
End Sub

Sub UpdateAllFields(doc As Document)
    Dim sec As Section
    Dim hdr As HeaderFooter
    Dim shp As Shape
    Dim fld As Field

    ' Met à jour tous les champs dans le corps principal du document
    doc.Activate
    Selection.WholeStory
    Selection.Fields.Update

    ' Met à jour les champs dans les en-têtes et pieds de page
    For Each sec In doc.Sections
        For Each hdr In sec.Headers
            For Each fld In hdr.Range.Fields
                fld.Update
            Next fld
        Next hdr
        For Each hdr In sec.Footers
            For Each fld In hdr.Range.Fields
                fld.Update
            Next fld
        Next hdr
    Next sec

    ' Met à jour les champs dans les zones de texte
    For Each shp In doc.Shapes
        If shp.Type = msoTextBox Then
            For Each fld In shp.TextFrame.TextRange.Fields
                fld.Update
            Next fld
        End If
    Next shp
End Sub


