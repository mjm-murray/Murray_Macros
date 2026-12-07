Attribute VB_Name = "one_click1"
'=========================================
' One-click export (same naming scheme):
'   - Active model (Part/Assembly) -> STEP
'   - Associated drawing           -> PDF
'
' Filename: PartNo-Description-Rev <Revision>.<ext>
'=========================================
Option Explicit

Const swDocPART As Long = 1
Const swDocASSEMBLY As Long = 2
Const swDocDRAWING As Long = 3

Sub main()

    Dim swApp As SldWorks.SldWorks
    Dim swModel As SldWorks.ModelDoc2
    Dim swDraw As SldWorks.ModelDoc2

    Dim modelPath As String, modelDir As String
    Dim stepOut As String, pdfOut As String

    Dim partNo As String, descr As String, rev As String
    Dim fileBase As String

    Set swApp = Application.SldWorks
    Set swModel = swApp.ActiveDoc

    If swModel Is Nothing Then
        MsgBox "No active document."
        Exit Sub
    End If

    If swModel.GetType <> swDocPART And swModel.GetType <> swDocASSEMBLY Then
        MsgBox "Open a Part or Assembly, then run this macro."
        Exit Sub
    End If

    modelPath = swModel.GetPathName
    If Len(modelPath) = 0 Then
        MsgBox "Please save the model first (needs a file path)."
        Exit Sub
    End If

    modelDir = Left$(modelPath, InStrRev(modelPath, "\") - 1)

    '----- Get naming properties from MODEL -----
    partNo = GetModelCustomProp(swModel, "PartNo")
    descr = GetModelCustomProp(swModel, "Description")
    rev = GetModelCustomProp(swModel, "Revision")

    'Fallbacks if not present
    If Len(Trim$(partNo)) = 0 Then partNo = FileNameNoExt(swModel.GetTitle)
    If Len(Trim$(descr)) = 0 Then descr = "NA"
    If Len(Trim$(rev)) = 0 Then rev = "NA"

    fileBase = BuildExportBaseName(partNo, descr, rev)

    '-------------------------
    ' Export STEP (model)
    '-------------------------
    stepOut = modelDir & "\" & fileBase & ".step"
    If swModel.SaveAs3(stepOut, 0, 0) = False Then
        MsgBox "STEP export failed:" & vbCrLf & stepOut
        Exit Sub
    End If

    '-------------------------
    ' Find and export PDF drawing
    '-------------------------
    Set swDraw = FindAndOpenDrawing(swApp, modelPath)

    If swDraw Is Nothing Then
        MsgBox "STEP exported, but no drawing was found to export as PDF." & vbCrLf & _
               "STEP: " & stepOut
        Exit Sub
    End If

    'Try to name PDF from DRAWING properties first; fallback to model properties
    Dim dPartNo As String, dDescr As String, dRev As String
    dPartNo = GetFileLevelCustomProp(swDraw, "PartNo")
    dDescr = GetFileLevelCustomProp(swDraw, "Description")
    dRev = GetFileLevelCustomProp(swDraw, "Revision")

    If Len(Trim$(dPartNo)) = 0 Then dPartNo = partNo
    If Len(Trim$(dDescr)) = 0 Then dDescr = descr
    If Len(Trim$(dRev)) = 0 Then dRev = rev

    pdfOut = modelDir & "\" & BuildExportBaseName(dPartNo, dDescr, dRev) & ".pdf"

    If swDraw.SaveAs3(pdfOut, 0, 0) = False Then
        MsgBox "PDF export failed:" & vbCrLf & pdfOut
        Exit Sub
    End If

    'Close the drawing we opened (optional)
    swApp.CloseDoc swDraw.GetTitle

    MsgBox "Done." & vbCrLf & _
           "STEP: " & stepOut & vbCrLf & _
           "PDF:  " & pdfOut

End Sub

'-----------------------------------------
' Naming helpers (matches your scheme)
'-----------------------------------------
Private Function BuildExportBaseName(ByVal partNo As String, ByVal descr As String, ByVal rev As String) As String
    ' Filename: PartNo-Description-Rev <Revision>
    BuildExportBaseName = SafeFileToken(partNo) & "-" & SafeFileToken(descr) & "-Rev " & SafeFileToken(rev)
End Function

Private Function SafeFileToken(ByVal s As String) As String
    'Remove characters illegal in Windows filenames and collapse whitespace
    Dim t As String
    t = Trim$(s)

    t = Replace$(t, "\", "-")
    t = Replace$(t, "/", "-")
    t = Replace$(t, ":", "-")
    t = Replace$(t, "*", "")
    t = Replace$(t, "?", "")
    t = Replace$(t, """", "")
    t = Replace$(t, "<", "")
    t = Replace$(t, ">", "")
    t = Replace$(t, "|", "-")

    Do While InStr(t, "  ") > 0
        t = Replace$(t, "  ", " ")
    Loop

    SafeFileToken = t
End Function

Private Function FileNameNoExt(ByVal title As String) As String
    Dim s As String, p As Long

    s = title
    If Right$(s, 1) = "*" Then s = Left$(s, Len(s) - 1)

    p = InStrRev(s, ".")
    If p > 0 Then s = Left$(s, p - 1)

    FileNameNoExt = s
End Function

'-----------------------------------------
' Property helpers
'-----------------------------------------
Private Function GetModelCustomProp(ByVal swModel As SldWorks.ModelDoc2, ByVal propName As String) As String
    'Try active configuration first, then file-level
    Dim confName As String
    confName = swModel.ConfigurationManager.ActiveConfiguration.Name

    Dim v As String
    v = GetCustomProp(swModel, confName, propName)
    If Len(Trim$(v)) = 0 Then v = GetCustomProp(swModel, "", propName)

    GetModelCustomProp = v
End Function

Private Function GetFileLevelCustomProp(ByVal swModel As SldWorks.ModelDoc2, ByVal propName As String) As String
    GetFileLevelCustomProp = GetCustomProp(swModel, "", propName)
End Function

Private Function GetCustomProp(ByVal swModel As SldWorks.ModelDoc2, ByVal configName As String, ByVal propName As String) As String
    Dim swMgr As SldWorks.CustomPropertyManager
    Dim valOut As String, resolvedVal As String
    Dim wasResolved As Boolean

    Set swMgr = swModel.Extension.CustomPropertyManager(configName)

    valOut = ""
    resolvedVal = ""
    wasResolved = False

    On Error Resume Next
    swMgr.Get6 propName, False, valOut, resolvedVal, wasResolved, False
    On Error GoTo 0

    If Len(Trim$(resolvedVal)) > 0 Then
        GetCustomProp = resolvedVal
    Else
        GetCustomProp = valOut
    End If
End Function

'-----------------------------------------
' Drawing lookup helper
'-----------------------------------------
Private Function FindAndOpenDrawing(ByVal swApp As SldWorks.SldWorks, ByVal modelPath As String) As SldWorks.ModelDoc2

    Dim folder As String, base As String, drwPath As String
    Dim errors As Long, warnings As Long

    folder = Left$(modelPath, InStrRev(modelPath, "\") - 1)
    base = Mid$(modelPath, InStrRev(modelPath, "\") + 1)
    base = FileNameNoExt(base)

    drwPath = folder & "\" & base & ".slddrw"

    If Dir(drwPath) = "" Then
        Set FindAndOpenDrawing = Nothing
        Exit Function
    End If

    Set FindAndOpenDrawing = swApp.OpenDoc6(drwPath, swDocDRAWING, swOpenDocOptions_Silent, "", errors, warnings)
End Function


