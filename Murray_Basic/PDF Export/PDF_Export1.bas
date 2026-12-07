Attribute VB_Name = "PDF_Export1"
Option Explicit

' --- Constants ---
Const swDocDRAWING       As Long = 3
Const swSaveVerCurrent   As Long = 0
Const swSaveOpSilent     As Long = 1

' Fixed export folder (change to suit your setup)
Const EXPORT_FOLDER As String = "C:\Nevados Vault\Export"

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

' --- Helper: join a folder and a filename with exactly one backslash ---
Private Function PathJoin(ByVal folder As String, ByVal fileName As String) As String
    If Len(folder) = 0 Then
        PathJoin = fileName
    ElseIf Right$(folder, 1) = "\" Then
        PathJoin = folder & fileName          ' e.g. "C:\" + "file"
    Else
        PathJoin = folder & "\" & fileName
    End If
End Function

' --- Helper: check folder exists on disk ---
Private Function FolderExists(ByVal folder As String) As Boolean
    FolderExists = (Dir(folder, vbDirectory) <> "")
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
Public Sub ExportDrawingPDF()

    Dim swApp        As SldWorks.SldWorks
    Dim swModel      As SldWorks.ModelDoc2

    Set swApp = Application.SldWorks
    Set swModel = swApp.ActiveDoc

    If swModel Is Nothing Then
        MsgBox "Open a drawing before running this macro.", vbCritical
        Exit Sub
    End If

    If swModel.GetType <> swDocDRAWING Then
        MsgBox "Open a drawing before running this macro.", vbCritical
        Exit Sub
    End If

    If Not FolderExists(EXPORT_FOLDER) Then
        MsgBox "Export folder not found:" & vbCrLf & EXPORT_FOLDER, vbCritical
        Exit Sub
    End If

    ExportDrawing swModel, EXPORT_FOLDER

End Sub

' === Drawing export (PDF only) ===
Private Sub ExportDrawing(swDrv As SldWorks.ModelDoc2, ByVal exportFolder As String)

    Dim swDrw   As SldWorks.DrawingDoc
    Dim swView  As SldWorks.View
    Dim swRef   As SldWorks.ModelDoc2
    Dim mgr     As SldWorks.CustomPropertyManager

    Dim partNo  As String
    Dim desc    As String
    Dim rev     As String
    Dim baseNm  As String
    Dim pdfP    As String
    Dim resp    As VbMsgBoxResult

    Set swDrw = swDrv

    If Len(swDrv.GetPathName) = 0 Then
        MsgBox "Please save the drawing before running this macro.", vbCritical
        Exit Sub
    End If

    ' -- find first referenced model (needed for the Description in the filename) --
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

    ' -- prepare full path --
    pdfP = PathJoin(exportFolder, baseNm & ".pdf")

    ' -- overwrite check --
    If FileExists(pdfP) Then
        resp = MsgBox("Export file already exists:" & vbCrLf & pdfP & vbCrLf & _
                      "Overwrite?", vbQuestion + vbYesNo, "Overwrite file?")
        If resp <> vbYes Then Exit Sub
    End If

    ' -- export --
    If Not SaveAndCheck(swDrv, pdfP, "PDF") Then Exit Sub

    MsgBox "Export succeeded:" & vbCrLf & pdfP, vbInformation

End Sub

