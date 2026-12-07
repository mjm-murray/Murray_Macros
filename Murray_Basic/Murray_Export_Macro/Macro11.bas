Attribute VB_Name = "Macro11"
'Update Instructions
'1) UPDATE THE LINES THAT SAY ME.PATH TO DESIRED FOLDER LOCATION. THIS LOCATION MUST ALSO BE UPDATED ON THE JobSelect form iteself (the bar on the GUI-ish form). THEY'RE CURRENTLY SET TO C:/
'2) The current format of the export is Part Number-Rev.extension
'    Let TopName = Model.GetTitle
'    Let TopNamee = Model.extension.CustomPropertyManager(confName).Get("Revision")
'    Let TopNameee = Model.extension.CustomPropertyManager(confName).Get("Description")

' ******************************************************************************
' Murray macro
' ******************************************************************************
Global Model3D As Boolean
Dim swApp As Object
Dim Model As Object
Dim Ok As Boolean
Dim i As Integer
Dim TopName, TopNameExt, TopNameLaenge, VglString, objName, TxtName As String
Dim FullName, Source, Destination As String
Dim Action As String
Dim ModType As Integer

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
If Not (Model Is Nothing) Then
    ModType = Model.GetType
Else
    MsgBox ("You must open a Part, Drawing or Assembly prior to running this macro")
    Exit Sub
End If

If (ModType <> swDocDRAWING) Then
    Model3D = True
    JobSelect.Output2D.Enabled = False
    JobSelect.PDF.Enabled = False
    JobSelect.DXF.Enabled = False
    JobSelect.DWG.Enabled = False

    JobSelect.Output3D.Enabled = True
    JobSelect.STEP.Enabled = True
    JobSelect.Para.Enabled = True
    JobSelect.STL.Enabled = True
Else
    Model3D = True
    JobSelect.Output2D.Enabled = True
    JobSelect.PDF.Enabled = True
    JobSelect.DXF.Enabled = True
    JobSelect.DWG.Enabled = True

    JobSelect.Output3D.Enabled = False
    JobSelect.STEP.Enabled = False
    JobSelect.Para.Enabled = False
    JobSelect.STL.Enabled = False
End If

JobSelect.Show

End Sub


