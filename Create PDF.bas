Attribute VB_Name = "Module2"
Sub ExportReportToPDF()

    Dim ws As Worksheet
    Dim PDFName As String
    Dim FullPath As String
    Dim PDFPath As String
    Dim Ans As VbMsgBoxResult
    Dim fd As FileDialog

    Set ws = ThisWorkbook.Worksheets("Report")

    If ws.PageSetup.PrintArea = "" Then
        MsgBox "No Print Area defined.", vbExclamation
        Exit Sub
    End If

    Application.ScreenUpdating = False

    'Page Setup
    With ws.PageSetup

        .Zoom = False
        .FitToPagesWide = 1
        .FitToPagesTall = 1

        .Orientation = xlPortrait 'keep to xlPortrait if needed

        .CenterHorizontally = True
        .CenterVertically = False

        .LeftMargin = Application.CentimetersToPoints(0.5)
        .RightMargin = Application.CentimetersToPoints(0.5)
        .TopMargin = Application.CentimetersToPoints(0.5)
        .BottomMargin = Application.CentimetersToPoints(0.5)

    End With

    PDFName = "Cash_Balance_Report_" & Format(Now, "yyyy-mm-dd_hh-nn") & ".pdf"

    Ans = MsgBox( _
        "Yes = Save in same folder as Excel file" & vbCrLf & _
        "No = Select save location", _
        vbYesNoCancel + vbQuestion, _
        "Export PDF")

    If Ans = vbCancel Then Exit Sub

    If Ans = vbYes Then

        If ThisWorkbook.Path = "" Then
            MsgBox "Please save the Excel file first.", vbExclamation
            Exit Sub
        End If

        FullPath = ThisWorkbook.Path & "\" & PDFName

    Else

        Set fd = Application.FileDialog(msoFileDialogFolderPicker)

        fd.Title = "Select Folder to Save PDF"

        If fd.Show <> -1 Then Exit Sub

        PDFPath = fd.SelectedItems(1)

        FullPath = PDFPath & "\" & PDFName

    End If

    ws.ExportAsFixedFormat _
        Type:=xlTypePDF, _
        Filename:=FullPath, _
        Quality:=xlQualityStandard, _
        IncludeDocProperties:=True, _
        IgnorePrintAreas:=False, _
        OpenAfterPublish:=True

    Application.ScreenUpdating = True

    MsgBox "PDF exported successfully!" & vbNewLine & " " & vbNewLine & "Copyright © 2026 | MIS Department | All Rights Reserved" & vbNewLine & vbCrLf & vbCrLf & FullPath, vbInformation

End Sub

