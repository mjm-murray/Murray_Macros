Attribute VB_Name = "Module1"
Option Explicit

Sub main()

    Dim swApp As SldWorks.SldWorks
    Dim swModel As SldWorks.ModelDoc2
    Dim swCustPropMgr As SldWorks.CustomPropertyManager
    Dim lRetVal As Long
    Dim PropName As String
    Dim PropValue As String

    ' Connect to SolidWorks
    Set swApp = Application.SldWorks
    Set swModel = swApp.ActiveDoc
    
    If swModel Is Nothing Then
        MsgBox "Please open a Drawing, Part, or Assembly first.", vbCritical
        Exit Sub
    End If

    PropName = "Watermark"
    PropValue = "PROTOTYPE ONLY: NOT FOR SERIES MANUFACTURE"

    ' Get the General Custom Property Manager
    Set swCustPropMgr = swModel.Extension.CustomPropertyManager("")

    ' --- LOGIC CHANGE ---
    ' 1. Try to UPDATE the existing property using Set2.
    '    Set2 returns 0 if successful (meaning the property was found and updated).
    lRetVal = swCustPropMgr.Set2(PropName, PropValue)

    ' 2. If lRetVal is NOT 0, the property likely doesn't exist yet.
    '    So we create it using Add3.
    If lRetVal <> 0 Then
        swCustPropMgr.Add3 PropName, _
                           swCustomInfoType_e.swCustomInfoText, _
                           PropValue, _
                           swCustomPropertyAddOption_e.swCustomPropertyOnlyIfNew
    End If

    ' Force a rebuild/save flag to ensure SolidWorks recognizes the change
    swModel.SetSaveFlag
    
    ' Optional: Notify user
    ' MsgBox "Watermark property updated.", vbInformation

End Sub

