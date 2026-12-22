Attribute VB_Name = "modPDFEngine"
Option Explicit

Public Sub ExportActiveSheetPDF()
    Dim wb As Workbook
    Dim ws As Worksheet
    Dim folderPath As String
    Dim filePath As String
    
    If ActiveWorkbook Is Nothing Then
        MsgBox "Please open a workbook first.", vbExclamation, "PDF Generator"
        Exit Sub
    End If
    
    If Not TypeOf ActiveSheet Is Worksheet Then
        MsgBox "Please select a standard worksheet to export.", vbExclamation, "PDF Generator"
        Exit Sub
    End If
    
    Set wb = ActiveWorkbook
    Set ws = ActiveSheet
    
    ' --- Output Folder ---
    ' ActiveWorkbook.Path = folder of the user's open workbook (recommended for .xlam)
    ' Change to ThisWorkbook.Path ONLY if you want files saved where the .xlam lives
    folderPath = wb.Path
    
    If folderPath = "" Then
        MsgBox "Please save this workbook first so the PDF has a destination folder.", vbExclamation, "PDF Generator"
        Exit Sub
    End If
    
    If Left$(LCase$(folderPath), 4) = "http" Then
        MsgBox "This workbook is synced via a web URL (OneDrive/SharePoint). Save a local copy or sync the folder locally before exporting.", vbExclamation, "PDF Generator"
        Exit Sub
    End If
    
    ' Output filename: [WorkbookName]_[SheetName].pdf
    filePath = folderPath & "\" & SanitizeFileName(StripExtension(wb.Name) & "_" & ws.Name) & ".pdf"
    
    On Error GoTo ErrHandler
    Application.ScreenUpdating = False
    
    ' Fit all columns onto 1 page wide (comment out these 6 lines to keep existing Page Setup)
    Application.PrintCommunication = False
    With ws.PageSetup
        .Zoom = False
        .FitToPagesWide = 1
        .FitToPagesTall = False
    End With
    Application.PrintCommunication = True
    
    ws.ExportAsFixedFormat _
        Type:=xlTypePDF, _
        fileName:=filePath, _
        Quality:=xlQualityStandard, _
        IncludeDocProperties:=True, _
        IgnorePrintAreas:=False, _
        OpenAfterPublish:=True
        
    Application.ScreenUpdating = True
    Exit Sub

ErrHandler:
    Application.PrintCommunication = True
    Application.ScreenUpdating = True
    If Err.Number = 1004 Then
        MsgBox "Could not save the PDF. Close the existing PDF if it is currently open and try again." & _
               vbCrLf & vbCrLf & filePath, vbCritical, "PDF Export Failed"
    Else
        MsgBox "Error " & Err.Number & ": " & Err.Description, vbCritical, "PDF Export Failed"
    End If
End Sub

Private Function StripExtension(ByVal fileName As String) As String
    Dim dotPos As Long
    dotPos = InStrRev(fileName, ".")
    If dotPos > 0 Then
        StripExtension = Left$(fileName, dotPos - 1)
    Else
        StripExtension = fileName
    End If
End Function

Private Function SanitizeFileName(ByVal rawName As String) As String
    Dim badChars As Variant
    Dim ch As Variant
    badChars = Array("\", "/", ":", "*", "?", """", "<", ">", "|")
    
    SanitizeFileName = rawName
    For Each ch In badChars
        SanitizeFileName = Replace(SanitizeFileName, CStr(ch), "_")
    Next ch
End Function

