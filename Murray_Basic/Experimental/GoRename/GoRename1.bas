Attribute VB_Name = "GoRename1"
' ******************************************************************************
' C:\Users\Jeff Jensen\AppData\Local\Temp\swx2888\Macro1.swb - macro recorded on 03/06/18 by Jeff Jensen
' ******************************************************************************
Dim swApp As Object

Dim swModel As ModelDoc2
Dim cusPropMgr As CustomPropertyManager
Dim config As Configuration
Dim propertyName As String
Dim valOut As String
Dim resolvedValOut As String
Dim newName As String
Dim wasResolved As Boolean
Dim boolstatus As Boolean
Dim longstatus As Long, longwarnings As Long

Sub main()

Set swApp = Application.SldWorks
Set swModel = swApp.ActiveDoc
Set cusPropMgr = swModel.Extension.CustomPropertyManager("")

' Update to the name of the custom property you want to rename the file with
propertyName = "PartNo"

' Get the property value
longstatus = cusPropMgr.Get5(propertyName, False, valOut, resolvedValOut, wasResolved)

' Create the new name with full path and extension
newName = Left(swModel.GetPathName, InStrRev(swModel.GetPathName, "\")) + valOut + Right(swModel.GetPathName, 7)

Dim fso As FileSystemObject
Set fso = CreateObject("Scripting.FileSystemObject")

If fso.FileExists(newName) Then
            ' Save As
        boolstatus = swModel.Extension.SaveAs(newName, 0, 0, Nothing, longstatus, longwarnings)
        Debug.Print ("Saved file:  " & boolstatus)

End If




End Sub
