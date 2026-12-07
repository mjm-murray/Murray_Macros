Attribute VB_Name = "Export_Bodies1"
Option Explicit

' --- Constants ---
Const swDocPART          As Long = 1
Const swDocDRAWING       As Long = 3
Const swSolidBody        As Long = 0
Const swSaveVerCurrent   As Long = 0
Const swSaveOpSilent     As Long = 1

Const EXPORT_FOLDER      As String = "C:\Users\mmurray\Documents\GitHub\3Dshare\Exports"

' --- Helper: read custom prop via Get5 ---
Private Function TryGetProp5( _
    mgr As SldWorks.CustomPropertyManager, _
    propName As String, _
    ByRef valOut As String _
) As Boolean
    Dim rawVal    As String
    Dim resVal    As String
    Dim wasRes    As Boolean
    Dim ret       As Long
    ret = mgr.Get5(propName, False, rawVal, resVal, wasRes)
    If ret <> 0 Then
        valOut = IIf(Len(resVal) > 0, resVal, rawVal)
        TryGetProp5 = True
    Else
        TryGetProp5 = False
    End If
End Function

' --- Helper: check file exists on disk ---
Private Function FileExists(filePath As String) As Boolean
    FileExists = (Dir(filePath) <> "")
End Function

' --- Helper: sanitize filename for Windows ---
Private Function SanitizeFileName(ByVal nameIn As String) As String
    Dim s As String
    Dim ch As Variant
    s = nameIn
    For Each ch In Array("\\", "/", ":", "*", "?", """", "<", ">", "|")
        s = Replace(s, ch, "_")
    Next ch
    s = Replace(s, vbCr, " ")
    s = Replace(s, vbLf, " ")
    s = Replace(s, vbTab, " ")
    Do While Len(s) > 0 And (Right$(s, 1) = " " Or Right$(s, 1) = ".")
        s = Left$(s, Len(s) - 1)
    Loop
    If Len(s) = 0 Then s = "Untitled"
    SanitizeFileName = s
End Function

' --- Helper: strip file extension from a filename ---
Private Function StripExtension(ByVal title As String) As String
    Dim dotPos As Long
    dotPos = InStrRev(title, ".")
    If dotPos > 1 Then
        StripExtension = Left$(title, dotPos - 1)
    Else
        StripExtension = title
    End If
End Function

' --- Helper: perform SaveAs4 + verify ---
Private Function SaveAndCheck( _
    doc As SldWorks.ModelDoc2, _
    path As String, _
    fmtName As String _
) As Boolean
    Dim errs   As Long, warns As Long
    doc.SaveAs4 path, swSaveVerCurrent, swSaveOpSilent, errs, warns
    If errs <> 0 Or Not FileExists(path) Then
        MsgBox fmtName & " export failed." & vbCrLf & _
               "Errors: " & errs & "  Warnings: " & warns, vbCritical
        SaveAndCheck = False
    Else
        SaveAndCheck = True
    End If
End Function

' === Main routine ===
Public Sub ExportDrawingAndReferencedModel()

    Dim swApp   As SldWorks.SldWorks
    Dim swModel As SldWorks.ModelDoc2

    Set swApp = Application.SldWorks
    Set swModel = swApp.ActiveDoc

    If swModel Is Nothing Then
        MsgBox "Open a drawing or part before running this macro.", vbCritical
        Exit Sub
    End If

    Select Case swModel.GetType
        Case swDocDRAWING
            ExportDrawing swModel
        Case swDocPART
            ExportPart swModel
        Case Else
            MsgBox "Open a drawing or part before running this macro.", vbCritical
    End Select

End Sub

' === Drawing export (original behavior) ===
Private Sub ExportDrawing(swDrv As SldWorks.ModelDoc2)

    Dim swDrw   As SldWorks.DrawingDoc
    Dim swView  As SldWorks.View
    Dim swRef   As SldWorks.ModelDoc2
    Dim mgr     As SldWorks.CustomPropertyManager

    Dim partNo  As String
    Dim desc    As String
    Dim rev     As String
    Dim baseNm  As String
    Dim pdfP    As String
    Dim stepP   As String
    Dim resp    As VbMsgBoxResult

    Set swDrw = swDrv

    If Len(swDrv.GetPathName) = 0 Then
        MsgBox "Please save the drawing before running this macro.", vbCritical
        Exit Sub
    End If

    ' -- find first referenced model --
    Set swView = swDrw.GetFirstView.GetNextView
    Do While Not swView Is Nothing
        If Not swView.ReferencedDocument Is Nothing Then
            Set swRef = swView.ReferencedDocument
            Exit Do
        End If
        Set swView = swView.GetNextView
    Loop

    If swRef Is Nothing Then
        MsgBox "No referenced part/assembly found in the drawing.", vbCritical
        Exit Sub
    End If

    ' -- Part Number = drawing filename (without extension) --
    partNo = StripExtension(swDrv.GetTitle)
    Dim sheetPos As Long
    sheetPos = InStr(1, partNo, " - Sheet", vbTextCompare)
    If sheetPos > 0 Then partNo = Left$(partNo, sheetPos - 1)

    ' -- pull Description from the referenced model --
    Set mgr = swRef.Extension.CustomPropertyManager("")
    If Not TryGetProp5(mgr, "Description", desc) Then desc = ""

    ' -- pull Revision from the drawing --
    Set mgr = swDrv.Extension.CustomPropertyManager("")
    If Not TryGetProp5(mgr, "Revision", rev) Then rev = ""

    ' -- build base filename: PartNo Rev Revision - Description --
    baseNm = partNo & " Rev " & rev & " - " & desc
    baseNm = SanitizeFileName(baseNm)

    ' -- prepare full paths --
    pdfP = EXPORT_FOLDER & "\" & baseNm & ".pdf"
    stepP = EXPORT_FOLDER & "\" & baseNm & ".step"

    ' -- overwrite check --
    If FileExists(pdfP) Or FileExists(stepP) Then
        resp = MsgBox("One or more export files already exist." & vbCrLf & _
                      "Overwrite all?", vbQuestion + vbYesNo, "Overwrite files?")
        If resp <> vbYes Then Exit Sub
    End If

    ' -- exports --
    If Not SaveAndCheck(swDrv, pdfP, "PDF") Then Exit Sub
    If Not SaveAndCheck(swRef, stepP, "STEP") Then Exit Sub

    MsgBox "All exports succeeded:" & vbCrLf & _
           pdfP & vbCrLf & stepP, vbInformation

End Sub

' === Part export (STEP; optional per-body) ===
Private Sub ExportPart(swModel As SldWorks.ModelDoc2)

    Dim swPart    As SldWorks.PartDoc
    Dim swBody    As SldWorks.Body2
    Dim vBodies   As Variant
    Dim baseNm    As String
    Dim stepP     As String
    Dim resp      As VbMsgBoxResult
    Dim bodyCount As Long
    Dim lb        As Long
    Dim i         As Long

    If Len(swModel.GetPathName) = 0 Then
        MsgBox "Please save the part before running this macro.", vbCritical
        Exit Sub
    End If

    Set swPart = swModel
    baseNm = SanitizeFileName(StripExtension(swModel.GetTitle))

    ' -- gather solid bodies --
    vBodies = swPart.GetBodies2(swSolidBody, False)
    If IsEmpty(vBodies) Then
        bodyCount = 0
    Else
        lb = LBound(vBodies)
        bodyCount = UBound(vBodies) - lb + 1
    End If

    If bodyCount = 0 Then
        MsgBox "The part contains no solid bodies to export.", vbCritical
        Exit Sub
    End If

    ' -- ask about per-body export only when there is more than one body --
    Dim perBody As Boolean
    perBody = False
    If bodyCount > 1 Then
        resp = MsgBox("This part has " & bodyCount & " bodies." & vbCrLf & _
                      "Export each body as a separate STEP file?", _
                      vbQuestion + vbYesNo, "Export individual bodies?")
        perBody = (resp = vbYes)
    End If

    If Not perBody Then
        ' -- single STEP of the whole model --
        stepP = EXPORT_FOLDER & "\" & baseNm & ".step"
        If FileExists(stepP) Then
            resp = MsgBox("Export file already exists:" & vbCrLf & stepP & vbCrLf & _
                          "Overwrite?", vbQuestion + vbYesNo, "Overwrite file?")
            If resp <> vbYes Then Exit Sub
        End If
        swModel.ClearSelection2 True
        If Not SaveAndCheck(swModel, stepP, "STEP") Then Exit Sub
        MsgBox "Export succeeded:" & vbCrLf & stepP, vbInformation
    Else
        ' -- one STEP per body: <base>-1.step, <base>-2.step, ... --
        Dim paths() As String
        Dim existing As String
        ReDim paths(1 To bodyCount)
        existing = ""
        For i = 1 To bodyCount
            paths(i) = EXPORT_FOLDER & "\" & baseNm & "-" & i & ".step"
            If FileExists(paths(i)) Then existing = existing & vbCrLf & paths(i)
        Next i

        If Len(existing) > 0 Then
            resp = MsgBox("One or more export files already exist:" & existing & vbCrLf & _
                          "Overwrite all?", vbQuestion + vbYesNo, "Overwrite files?")
            If resp <> vbYes Then Exit Sub
        End If

        For i = 1 To bodyCount
            Set swBody = vBodies(lb + i - 1)
            ' selecting a single body makes STEP export only that body
            swModel.ClearSelection2 True
            swBody.Select2 False, Nothing
            If Not SaveAndCheck(swModel, paths(i), "STEP (body " & i & ")") Then
                swModel.ClearSelection2 True
                Exit Sub
            End If
        Next i
        swModel.ClearSelection2 True

        MsgBox "All body exports succeeded (" & bodyCount & " files):" & vbCrLf & _
               paths(1) & " ... " & paths(bodyCount), vbInformation
    End If

End Sub

