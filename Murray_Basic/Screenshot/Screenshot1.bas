Attribute VB_Name = "Screenshot1"
Dim swApp As SldWorks.SldWorks
Dim swModel As SldWorks.ModelDoc2
Dim swExportData As SldWorks.ExportPdfData
Dim boolstatus As Boolean
Dim path As String

Sub main()
    Set swApp = Application.SldWorks
    Set swModel = swApp.ActiveDoc
    
    If swModel Is Nothing Then Exit Sub
    
    ' Define file path
    path = Left(swModel.GetPathName, InStrRev(swModel.GetPathName, ".")) & "png"
    
    ' Save with transparency (Ensure PNG Options in SW are set to remove background)
    boolstatus = swModel.Extension.SaveAs(path, swSaveAsCurrentVersion, swSaveAsOptions_Silent, Nothing, 0, 0)
    
    ' Open the saved file
    If boolstatus Then
        Shell "cmd /c start " & Chr(34) & Chr(34) & " " & path, vbHide
    End If
End Sub
