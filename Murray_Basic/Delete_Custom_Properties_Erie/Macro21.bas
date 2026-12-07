Attribute VB_Name = "Macro21"

Dim swApp As SldWorks.SldWorks
Dim modelDoc As SldWorks.ModelDoc2
Dim CustomPropertyMgr As SldWorks.CustomPropertyManager
Dim config As SldWorks.Configuration
Dim cusPropMgr As SldWorks.CustomPropertyManager
Dim lRetVal As Long
Dim vPropNames As Variant
Dim vPropTypes As Variant
Dim vPropValues As Variant
Dim resolved As Variant
Dim nNbrProps As Long
Dim vPropOldTitle
Dim j As Long
Dim retval

Sub main()

    Set swApp = Application.SldWorks
    Set modelDoc = swApp.ActiveDoc
    
' make sure active doc is a model
    If (modelDoc.GetType = swDocDRAWING) Then
        MsgBox "The Active SolidWorks Document must be a MODEL, not a DRAWING.", vbonly, "Not a MODEL"
        End
    End If

    Set CustomPropertyMgr = modelDoc.Extension.CustomPropertyManager("")
    Set config = modelDoc.GetActiveConfiguration
    Set cusPropMgr = config.CustomPropertyManager



    nNbrProps = cusPropMgr.Count
    


' add custom property
    retval = modelDoc.AddCustomInfo("Description", "Text", "")


End Sub

