Attribute VB_Name = "Delete_Props_v21"
Option Explicit

Sub DeleteAllConfigSpecificProperties()
    Dim swApp As SldWorks.SldWorks
    Dim swModel As SldWorks.ModelDoc2
    Dim swConf As SldWorks.Configuration
    Dim swCustPropMgr As SldWorks.CustomPropertyManager
    Dim propNames As Variant
    Dim propCount As Long
    Dim i As Long
    
    Set swApp = Application.SldWorks
    Set swModel = swApp.ActiveDoc
    
    If Not swModel Is Nothing Then
        If swModel.GetType = swDocPART Or swModel.GetType = swDocASSEMBLY Then
            Set swConf = swModel.GetActiveConfiguration
            If Not swConf Is Nothing Then
                Set swCustPropMgr = swConf.CustomPropertyManager
                
                propNames = swCustPropMgr.GetNames
                
                propCount = UBound(propNames)
                If propCount >= 0 Then
                    For i = 0 To propCount
                        swCustPropMgr.Delete2 propNames(i)
                    Next i
                    
                    MsgBox "All configuration-specific properties deleted.", vbInformation, "Macro Complete"
                Else
                    MsgBox "No configuration-specific properties found.", vbExclamation, "Error"
                End If
            Else
                MsgBox "No active configuration found.", vbExclamation, "Error"
            End If
        Else
            MsgBox "This macro is intended for part and assembly documents only.", vbExclamation, "Error"
        End If
    Else
        MsgBox "No active document found.", vbExclamation, "Error"
    End If
End Sub
