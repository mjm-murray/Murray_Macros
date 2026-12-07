Attribute VB_Name = "Macro11"


' ******************************************************************************

' SaveAutoPdfDxfDwg.swp   created 18/01/2018, ALB

' Macro allowing the creation automatically of 2d and 3d formats
' ******************************************************************************

Dim swApp As Object
Dim Model As Object
Dim Ok As Boolean
Dim i As Integer
Dim TopName, TopNameExt, TopNameLaenge, VglString, ObjName, TxtName As String
Dim FullName, Source, Destination As String
Dim Action As String
Global Model3D As Boolean


Const swDocPART = 1
Const swDocASSEMBLY = 2
Const swDocDRAWING = 3
Const swTiffScreenOrPrintCapture = 6
Const swTiffImageType = 7
Const swTiffCompressionScheme = 8
Const swTiffPrintDPI = 9
Const swTiffPrintPaperSize = 10
Const swTiffPrintScaleFactor = 11


Sub main()

Set swApp = CreateObject("SldWorks.Application")
Set Model = swApp.ActiveDoc
Model3D = False

If (Model.GetType <> swDocDRAWING) Then
    
    Model3D = True
    
    JobSelect.Output2D.Enabled = False
        JobSelect.PDF.Enabled = False
        JobSelect.DXF.Enabled = False
        JobSelect.DWG.Enabled = False
    
    JobSelect.Output3D.Enabled = True
        JobSelect.STEP.Enabled = True
        JobSelect.Para.Enabled = True
        

Else

    Model3D = False
    
    JobSelect.Output2D.Enabled = True
        JobSelect.PDF.Enabled = True
        JobSelect.DXF.Enabled = True
        JobSelect.DWG.Enabled = True
        
    JobSelect.Output3D.Enabled = False
        JobSelect.STEP.Enabled = False
        JobSelect.Para.Enabled = False
        
   
End If

  JobSelect.Show

End Sub

