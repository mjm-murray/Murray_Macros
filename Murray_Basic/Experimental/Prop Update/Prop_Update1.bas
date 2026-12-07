Attribute VB_Name = "Prop_Update1"
Option Explicit

Sub main()

    Dim swApp As SldWorks.SldWorks
    Dim swModel As SldWorks.ModelDoc2

    Set swApp = Application.SldWorks
    Set swModel = swApp.ActiveDoc

    If swModel Is Nothing Then Exit Sub

    If swModel.GetType = swDocumentTypes_e.swDocDRAWING Then
        ProcessModelsReferencedByDrawing swApp, swModel
    ElseIf swModel.GetType = swDocumentTypes_e.swDocPART Or swModel.GetType = swDocumentTypes_e.swDocASSEMBLY Then
        'Optional: allow running directly on models too
        If ConfirmRun(swApp) Then
            UpdateModelProps swApp, swModel
        End If
    Else
        Exit Sub
    End If

End Sub

'========================
' DRAWING: process referenced models
'========================
Private Sub ProcessModelsReferencedByDrawing(ByVal swApp As SldWorks.SldWorks, ByVal swDrwModel As SldWorks.ModelDoc2)

    Dim swDraw As SldWorks.DrawingDoc
    Set swDraw = swDrwModel

    If Not ConfirmRun(swApp) Then Exit Sub

    Dim dict As Object
    Set dict = CreateObject("Scripting.Dictionary") 'path -> True

    Dim swView As SldWorks.View
    Set swView = swDraw.GetFirstView

    'First view is the sheet; model views start at next
    If Not swView Is Nothing Then Set swView = swView.GetNextView

    Do While Not swView Is Nothing

        Dim refPath As String
        refPath = swView.GetReferencedModelName

        If Len(refPath) > 0 Then
            If Not dict.Exists(UCase$(refPath)) Then
                dict.Add UCase$(refPath), True
            End If
        End If

        Set swView = swView.GetNextView
    Loop

    If dict.Count = 0 Then
        swApp.SendMsgToUser2 "No referenced models found in this drawing.", _
            swMessageBoxIcon_e.swMbInformation, swMessageBoxBtn_e.swMbOk
        Exit Sub
    End If

    Dim k As Variant
    For Each k In dict.Keys

        Dim modelPath As String
        modelPath = CStr(k)

        Dim swRefModel As SldWorks.ModelDoc2
        Set swRefModel = GetOrOpenModel(swApp, modelPath)

        If Not swRefModel Is Nothing Then
            If swRefModel.GetType = swDocumentTypes_e.swDocPART Or swRefModel.GetType = swDocumentTypes_e.swDocASSEMBLY Then
                UpdateModelProps swApp, swRefModel
            End If
        End If

    Next k

    swApp.SendMsgToUser2 "Done. Updated custom properties for " & CStr(dict.Count) & " referenced model(s).", _
        swMessageBoxIcon_e.swMbInformation, swMessageBoxBtn_e.swMbOk

End Sub

'========================
' Update model custom properties (your logic)
'========================
Private Sub UpdateModelProps(ByVal swApp As SldWorks.SldWorks, ByVal swModel As SldWorks.ModelDoc2)

    Dim swCustPropMgr As SldWorks.CustomPropertyManager
    Dim vConfigNames As Variant
    Dim vConfigPropNames As Variant
    Dim i As Long, j As Long

    Dim fileName As String
    fileName = GetModelFileName(swModel)

    'Delete ALL configuration-specific custom properties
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

    'File-level (Custom tab) properties
    Set swCustPropMgr = swModel.Extension.CustomPropertyManager("")

    'PartNo = $PRP:"SW-File Name"
    swCustPropMgr.Add3 "PartNo", swCustomInfoType_e.swCustomInfoText, _
        "$PRP:""SW-File Name""", swCustomPropertyAddOption_e.swCustomPropertyReplaceValue

    'Material = SW-Material@<filename>
    swCustPropMgr.Add3 "Material", swCustomInfoType_e.swCustomInfoText, _
        "SW-Material@" & fileName, swCustomPropertyAddOption_e.swCustomPropertyReplaceValue

    'Delete Weight if it exists
    swCustPropMgr.Delete2 "Weight"

    'Mass = SW-Mass@<filename>
    swCustPropMgr.Add3 "Mass", swCustomInfoType_e.swCustomInfoText, _
        "SW-Mass@" & fileName, swCustomPropertyAddOption_e.swCustomPropertyReplaceValue

    swModel.EditRebuild3

    Dim lErrors As Long, lWarnings As Long
    swModel.Save3 swSaveAsOptions_e.swSaveAsOptions_Silent, lErrors, lWarnings

End Sub

'========================
' Confirmation (once)
'========================
Private Function ConfirmRun(ByVal swApp As SldWorks.SldWorks) As Boolean

    Dim response As Long

    response = swApp.SendMsgToUser2( _
        "This macro will:" & vbCrLf & _
        "• Delete ALL configuration-specific custom properties" & vbCrLf & _
        "• Update file-level properties (PartNo, Material, Mass)" & vbCrLf & _
        "• Delete the Weight property if present" & vbCrLf & vbCrLf & _
        "Continue?", _
        swMessageBoxIcon_e.swMbWarning, _
        swMessageBoxBtn_e.swMbYesNo)

    ConfirmRun = (response = swMessageBoxResult_e.swMbHitYes)

End Function

'========================
' Get referenced model: use existing open doc if possible; otherwise open silently
'========================
Private Function GetOrOpenModel(ByVal swApp As SldWorks.SldWorks, ByVal modelPath As String) As SldWorks.ModelDoc2

    Dim swRefModel As SldWorks.ModelDoc2
    Set swRefModel = swApp.GetOpenDocumentByName(modelPath)
    If Not swRefModel Is Nothing Then
        Set GetOrOpenModel = swRefModel
        Exit Function
    End If

    Dim docType As Long
    docType = GuessDocTypeFromPath(modelPath)
    If docType = -1 Then Exit Function

    Dim errs As Long, warns As Long
    Set swRefModel = swApp.OpenDoc6(modelPath, docType, swOpenDocOptions_Silent, "", errs, warns)

    Set GetOrOpenModel = swRefModel

End Function

Private Function GuessDocTypeFromPath(ByVal path As String) As Long
    Dim ext As String
    ext = LCase$(Mid$(path, InStrRev(path, ".") + 1))

    Select Case ext
        Case "sldprt": GuessDocTypeFromPath = swDocumentTypes_e.swDocPART
        Case "sldasm": GuessDocTypeFromPath = swDocumentTypes_e.swDocASSEMBLY
        Case Else: GuessDocTypeFromPath = -1
    End Select
End Function

'========================
' Helper: returns file name with extension only
'========================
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
        If Len(title) > 0 Then
            If Right$(title, 1) = "*" Then title = Left$(title, Len(title) - 1)
        End If
        GetModelFileName = title
    End If

End Function


