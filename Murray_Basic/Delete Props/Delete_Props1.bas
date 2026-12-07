Attribute VB_Name = "Delete_Props1"
Option Explicit

Sub main()

    Dim swApp           As SldWorks.SldWorks
    Dim swModel         As SldWorks.ModelDoc2
    Dim swCustPropMgr   As SldWorks.CustomPropertyManager

    Dim vConfigNames        As Variant
    Dim vConfigPropNames    As Variant

    Dim i               As Long
    Dim j               As Long
    Dim lErrors         As Long
    Dim lWarnings       As Long

    Dim fileName        As String
    Dim response        As Long

    Set swApp = Application.SldWorks
    Set swModel = swApp.ActiveDoc

    If swModel Is Nothing Then Exit Sub

    If swModel.GetType <> swDocumentTypes_e.swDocASSEMBLY _
       And swModel.GetType <> swDocumentTypes_e.swDocPART Then
        Exit Sub
    End If

    '--------------------------------------------
    ' Confirmation popup
    '--------------------------------------------
    response = swApp.SendMsgToUser2( _
        "This macro will:" & vbCrLf & _
        "• Delete ALL configuration-specific custom properties" & vbCrLf & _
        "• Update file-level properties (PartNo, Material, Mass)" & vbCrLf & _
        "• Delete the Weight property if present" & vbCrLf & vbCrLf & _
        "Do you want to continue?", _
        swMessageBoxIcon_e.swMbWarning, _
        swMessageBoxBtn_e.swMbYesNo)

    If response <> swMessageBoxResult_e.swMbHitYes Then
        Exit Sub
    End If

    fileName = GetModelFileName(swModel)

    '--------------------------------------------
    ' Delete ALL configuration-specific custom properties
    '--------------------------------------------
    vConfigNames = swModel.GetConfigurationNames

    If IsEmpty(vConfigNames) = False Then
        For i = 0 To UBound(vConfigNames)

            Set swCustPropMgr = swModel.Extension.CustomPropertyManager(CStr(vConfigNames(i)))
            vConfigPropNames = swCustPropMgr.GetNames

            If IsEmpty(vConfigPropNames) = False Then
                For j = 0 To UBound(vConfigPropNames)
                    swCustPropMgr.Delete2 CStr(vConfigPropNames(j))
                Next j
            End If

        Next i
    End If

    '--------------------------------------------
    ' File-level (Custom tab) properties
    '--------------------------------------------
    Set swCustPropMgr = swModel.Extension.CustomPropertyManager("")

    '1) PartNo = $PRP:"SW-File Name"
    swCustPropMgr.Add3 "PartNo", swCustomInfoType_e.swCustomInfoText, _
        "$PRP:""SW-File Name""", swCustomPropertyAddOption_e.swCustomPropertyReplaceValue

    '2) Material = "SW-Material@<filename>"
    swCustPropMgr.Add3 "Material", swCustomInfoType_e.swCustomInfoText, _
        """SW-Material@" & fileName & """", swCustomPropertyAddOption_e.swCustomPropertyReplaceValue

    '3) Delete Weight if it exists
    swCustPropMgr.Delete2 "Weight"

    '4) Mass = SW-Mass@<filename>
    swCustPropMgr.Add3 "Mass", swCustomInfoType_e.swCustomInfoText, _
        """SW-Mass@" & fileName & """", swCustomPropertyAddOption_e.swCustomPropertyReplaceValue

    swModel.EditRebuild3

    If swModel.Save3(swSaveAsOptions_e.swSaveAsOptions_Silent, lErrors, lWarnings) = False Then
        swApp.SendMsgToUser2 "Error: Failed to save model document '" & swModel.GetTitle & "'.", _
            swMessageBoxIcon_e.swMbStop, swMessageBoxBtn_e.swMbOk
        Exit Sub
    End If

End Sub

'------------------------------------------------
' Helper: returns file name with extension only
'------------------------------------------------
Private Function GetModelFileName(ByVal swModel As SldWorks.ModelDoc2) As String

    Dim pathName As String
    Dim title As String
    Dim pos As Long

    pathName = swModel.GetPathName

    If Len(pathName) > 0 Then
        pos = InStrRev(pathName, "\")
        If pos > 0 Then
            GetModelFileName = Mid$(pathName, pos + 1)
        Else
            GetModelFileName = pathName
        End If
    Else
        title = swModel.GetTitle

        'Remove trailing * if unsaved changes
        If Len(title) > 0 Then
            If Right$(title, 1) = "*" Then
                title = Left$(title, Len(title) - 1)
            End If
        End If

        GetModelFileName = title
    End If

End Function

