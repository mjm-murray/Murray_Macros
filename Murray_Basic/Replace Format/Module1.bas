Attribute VB_Name = "Module1"
Option Explicit

Dim swApp As SldWorks.SldWorks
Dim swModel As SldWorks.ModelDoc2
Dim swDraw As SldWorks.DrawingDoc
Dim swSheet As SldWorks.Sheet

Sub main()

    Dim firstSheetFormat As String
    Dim subsequentSheetFormat As String
    Dim sheetNames As Variant
    Dim i As Integer
    
    Set swApp = Application.SldWorks
    Set swModel = swApp.ActiveDoc
    
    If swModel Is Nothing Then
        MsgBox "No document is open."
        Exit Sub
    End If
    
    If swModel.GetType <> swDocDRAWING Then
        MsgBox "Active document is not a drawing."
        Exit Sub
    End If
    
    Set swDraw = swModel
    
    ' Paths to sheet formats
    firstSheetFormat = "C:\Nevados Vault\Templates\Sheet Formats\metric-part-wm.slddrt"
    subsequentSheetFormat = "C:\Nevados Vault\Templates\Sheet Formats\PRT-CHILD.slddrt"
    
    ' Check that files exist
    If Dir(firstSheetFormat) = "" Then
        MsgBox "First sheet format file not found: " & firstSheetFormat
        Exit Sub
    End If
    
    If Dir(subsequentSheetFormat) = "" Then
        MsgBox "Subsequent sheet format file not found: " & subsequentSheetFormat
        Exit Sub
    End If
    
    ' Get all sheets
    sheetNames = swDraw.GetSheetNames
    
    For i = 0 To UBound(sheetNames)
        Set swSheet = swDraw.Sheet(sheetNames(i))
        
        If i = 0 Then
            ' First sheet
            swSheet.SetTemplateName firstSheetFormat
        Else
            ' Subsequent sheets
            swSheet.SetTemplateName subsequentSheetFormat
        End If
        
        swSheet.ReloadTemplate False
    Next i
    
    swModel.EditRebuild3
    swModel.ForceRebuild3 False
    
    MsgBox "Sheet formats updated successfully!" & vbCrLf & _
           "First sheet: " & firstSheetFormat & vbCrLf & _
           "Other sheets: " & subsequentSheetFormat

End Sub


