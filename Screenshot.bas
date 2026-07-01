Attribute VB_Name = "Module1"
Sub CopyPrintAreaToClipboard()

    Dim ws As Worksheet
    Dim rng As Range

    Set ws = ThisWorkbook.Worksheets("Report")

    ws.Activate

    If ws.PageSetup.PrintArea = "" Then
        MsgBox "No Print Area defined."
        Exit Sub
    End If

    Set rng = ws.Range(ws.PageSetup.PrintArea)

    rng.CopyPicture Appearance:=xlScreen, Format:=xlBitmap

    MsgBox "Screenshot copied to clipboard." & vbNewLine & "" & vbNewLine & "Copyright © 2026 | MIS Department | All Rights Reserved"

End Sub
