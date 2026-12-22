Attribute VB_Name = "modRibbonCallbacks"
Option Explicit

Public Sub Ribbon_ExportActiveSheet(ByVal control As IRibbonControl)
    modPDFEngine.ExportActiveSheetPDF
End Sub
