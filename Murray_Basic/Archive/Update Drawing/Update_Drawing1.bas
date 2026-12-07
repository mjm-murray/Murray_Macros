Attribute VB_Name = "Update_Drawing1"
' ******************************************************************************
' C:\Users\MikeMurray\AppData\Local\Temp\swx50584\Macro1.swb - macro recorded on 08/29/25 by MikeMurray
' ******************************************************************************
Dim swApp As Object

Dim Part As Object
Dim boolstatus As Boolean
Dim longstatus As Long, longwarnings As Long

Sub main()

Set swApp = Application.SldWorks

Set Part = swApp.ActiveDoc
Dim COSMOSWORKSObj As Object
Dim CWAddinCallBackObj As Object
Set CWAddinCallBackObj = swApp.GetAddInObject("CosmosWorks.CosmosWorks")
Set COSMOSWORKSObj = CWAddinCallBackObj.COSMOSWORKS
End Sub
