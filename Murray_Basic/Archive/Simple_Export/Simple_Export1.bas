Attribute VB_Name = "Simple_Export1"
Option Explicit

' ===================== USER SETTINGS =====================
' If EXPORT_DIR = "" then export next to the source file.
' Otherwise, files go to this folder (auto-created if needed).
Private Const EXPORT_DIR As String = "C:\Nevados Vault\Export"
' =========================================================

' Property names expected in your workflow (primary keys)
Private Const PRP_PARTNO As String = "PartNo"
Private Const PRP_REV As String = "Revision"
Private Const PRP_DESC As String = "Description"

' SW doc type enums (kept local to avoid references)
Private Const swDocPART As Long = 1
Private Const swDocASSEMBLY As Long = 2
Private Const swDocDRAWING As Long = 3

' Save options
Private Const swSaveAsOptions_Silent As Long = 1 ' no UI

' ========= ENTRY =========
Sub main()
    Dim swApp As Object, swModel As Object
    On Error GoTo EH

    Set swApp = GetObject(, "SldWorks.Application")
    If swApp Is Nothing Then Set swApp = CreateObject("SldWorks.Application")

    Set swModel = swApp.ActiveDoc
    If swModel Is Nothing Then
        MsgBox "Open a Part, Assembly, or Drawing before running.", vbExclamation
        Exit Sub
    End If

    Select Case swModel.GetType
        Case swDocPART, swDocASSEMBLY
            ExportSTEP swApp, swModel
        Case swDocDRAWING
            ExportPDF swApp, swModel
        Case Else
            MsgBox "Unsupported document type.", vbExclamation
    End Select

    Exit Sub
EH:
    MsgBox "Export failed: " & Err.Description, vbCritical
End Sub

' ==================== EXPORT: STEP (3D) ====================
Private Sub ExportSTEP(swApp As Object, swModel As Object)
    Dim partNo As String, rev As String, desc As String
    Get3DProps swModel, partNo, rev, desc

    Dim baseName As String, outDir As String, outPath As String
    baseName = BuildBaseName(partNo, rev)
    outDir = ResolveOutDir(swModel)
    EnsureDir outDir
    outPath = outDir & "\" & baseName & ".step"

    ' Remove an existing target to avoid read-only overwrite issues
    DeleteIfExists outPath

    ' If assembly: resolve components; always rebuild
    If swModel.GetType = swDocASSEMBLY Then
        On Error Resume Next
        swModel.ResolveAllLightWeightComponents False
        On Error GoTo 0
    End If
    swModel.ForceRebuild3 False

    ' Preferred: STEP export via ExportFileData
    Dim stepData As Object, ok As Boolean, nErr As Long, nWrn As Long
    Set stepData = TryCreateStepData(swApp)

    If Not stepData Is Nothing Then
        ok = swModel.Extension.SaveAs(outPath, 0, swSaveAsOptions_Silent, stepData, nErr, nWrn)
        If Not ok Or nErr <> 0 Then
            ' Fallback: SaveAs3 based on extension
            ok = swModel.SaveAs3(outPath, 0, swSaveAsOptions_Silent)
        End If
    Else
        ok = swModel.SaveAs3(outPath, 0, swSaveAsOptions_Silent)
    End If

    If Not ok Then
        ' Last-chance retry after rebuild
        swModel.ForceRebuild3 False
        ok = swModel.SaveAs3(outPath, 0, swSaveAsOptions_Silent)
    End If

    If Not ok Then Err.Raise vbObjectError + 101, , "STEP export failed: " & outPath
End Sub

' ==================== EXPORT: PDF (2D) ====================
Private Sub ExportPDF(swApp As Object, swDrw As Object)
    Dim partNo As String, rev As String, desc As String
    GetDrawingProps swDrw, partNo, rev, desc

    Dim baseName As String, outDir As String, outPath As String
    baseName = BuildBaseName(partNo, rev)
    outDir = ResolveOutDir(swDrw)
    EnsureDir outDir
    outPath = outDir & "\" & baseName & ".pdf"

    ' Remove an existing target to avoid read-only overwrite issues
    DeleteIfExists outPath

    Dim pdfData As Object, ok As Boolean, nErr As Long, nWrn As Long
    Set pdfData = TryCreatePdfData(swApp)

    If Not pdfData Is Nothing Then
        On Error Resume Next
        pdfData.ViewPdfAfterSaving = False
        pdfData.ExportAs3D = False
        pdfData.ExportAllSheets = True
        On Error GoTo 0

        ok = swDrw.Extension.SaveAs(outPath, 0, swSaveAsOptions_Silent, pdfData, nErr, nWrn)
        If Not ok Or nErr <> 0 Then
            ok = swDrw.SaveAs3(outPath, 0, swSaveAsOptions_Silent)
        End If
    Else
        ok = swDrw.SaveAs3(outPath, 0, swSaveAsOptions_Silent)
    End If

    If Not ok Then
        swDrw.ForceRebuild3 False
        ok = swDrw.SaveAs3(outPath, 0, swSaveAsOptions_Silent)
    End If

    If Not ok Then Err.Raise vbObjectError + 102, , "PDF export failed: " & outPath
End Sub

' ==================== PROPERTY GATHERING ====================
Private Sub Get3DProps(swModel As Object, ByRef partNo As String, ByRef rev As String, ByRef desc As String)
    Dim confName As String: confName = swModel.GetActiveConfiguration.Name

    partNo = GetPropWithAliases(swModel, confName, Array(PRP_PARTNO, "Part Number", "SW-Part Number", "SW-File Name"))
    rev = GetPropWithAliases(swModel, confName, Array(PRP_REV, "Rev", "SW-Revision"))
    desc = GetPropWithAliases(swModel, confName, Array(PRP_DESC, "SW-Description", "Description"))

    ' Final fallbacks
    If Len(partNo) = 0 Then partNo = StripExt(swModel.GetTitle)
    If Len(rev) = 0 Then rev = "NA"
End Sub

Private Sub GetDrawingProps(swDrw As Object, ByRef partNo As String, ByRef rev As String, ByRef desc As String)
    ' Try drawing-level first
    partNo = GetPropWithAliases(swDrw, "", Array(PRP_PARTNO, "Part Number", "SW-Part Number", "SW-File Name"))
    rev = GetPropWithAliases(swDrw, "", Array(PRP_REV, "Rev", "SW-Revision"))
    desc = GetPropWithAliases(swDrw, "", Array(PRP_DESC, "SW-Description", "Description"))

    ' If any are missing, try first view's referenced model
    If Len(partNo) = 0 Or Len(rev) = 0 Or Len(desc) = 0 Then
        Dim vSheets As Variant, swSheet As Object, vViews As Variant, swView As Object, refDoc As Object
        vSheets = swDrw.GetSheetNames
        If IsArray(vSheets) Then
            Set swSheet = swDrw.Sheet(vSheets(0))
            vViews = swSheet.GetViews
            If IsArray(vViews) Then
                Set swView = vViews(0)
                If Not swView Is Nothing Then
                    Set refDoc = swView.ReferencedDocument
                    If Not refDoc Is Nothing Then
                        Dim conf As String: conf = swView.ReferencedConfiguration
                        If Len(partNo) = 0 Then partNo = GetPropWithAliases(refDoc, conf, Array(PRP_PARTNO, "Part Number", "SW-Part Number", "SW-File Name"))
                        If Len(rev) = 0 Then rev = GetPropWithAliases(refDoc, conf, Array(PRP_REV, "Rev", "SW-Revision"))
                        If Len(desc) = 0 Then desc = GetPropWithAliases(refDoc, conf, Array(PRP_DESC, "SW-Description", "Description"))
                    End If
                End If
            End If
        End If
    End If

    If Len(partNo) = 0 Then partNo = StripExt(swDrw.GetTitle)
    If Len(rev) = 0 Then rev = "NA"
End Sub

' Try aliases, config->doc, resolve $PRP, and fuzzy match
Private Function GetPropWithAliases(swModel As Object, confName As String, aliases As Variant) As String
    Dim i As Long, val As String

    ' Exact-name tries
    For i = LBound(aliases) To UBound(aliases)
        val = ReadPrp(swModel, confName, CStr(aliases(i)))
        If Len(val) > 0 Then GetPropWithAliases = val: Exit Function

        ' Try @ (document scope) if config empty
        val = ReadPrp(swModel, "", CStr(aliases(i)))
        If Len(val) > 0 Then GetPropWithAliases = val: Exit Function
    Next i

    ' Fuzzy find: any custom prop that “looks like” the alias (e.g., Rev)
    val = FindFuzzyProp(swModel, confName, aliases)
    If Len(val) > 0 Then GetPropWithAliases = val: Exit Function

    val = FindFuzzyProp(swModel, "", aliases)
    If Len(val) > 0 Then GetPropWithAliases = val: Exit Function
End Function

Private Function FindFuzzyProp(swModel As Object, confName As String, aliases As Variant) As String
    On Error GoTo Done
    Dim mgr As Object: Set mgr = swModel.Extension.CustomPropertyManager(confName)
    If mgr Is Nothing Then GoTo Done

    Dim names As Variant: names = mgr.GetNames
    If IsEmpty(names) Then GoTo Done

    Dim i As Long, nm As String
    For i = LBound(names) To UBound(names)
        nm = CStr(names(i))
        If LooksLikeAlias(nm, aliases) Then
            FindFuzzyProp = ReadPrp(swModel, confName, nm)
            If Len(FindFuzzyProp) = 0 Then
                FindFuzzyProp = ReadPrp(swModel, "", nm)
            End If
            If Len(FindFuzzyProp) > 0 Then Exit Function
        End If
    Next i
Done:
End Function

Private Function LooksLikeAlias(nm As String, aliases As Variant) As Boolean
    Dim i As Long, a As String
    Dim norm As String: norm = LCase$(Replace(Replace(nm, " ", ""), "-", ""))
    For i = LBound(aliases) To UBound(aliases)
        a = LCase$(Replace(Replace(CStr(aliases(i)), " ", ""), "-", ""))
        If InStr(norm, a) > 0 Or InStr(a, norm) > 0 Then
            LooksLikeAlias = True: Exit Function
        End If
        ' Special case for rev: match any key containing "rev"
        If InStr(norm, "rev") > 0 And InStr(LCase$(a), "rev") > 0 Then
            LooksLikeAlias = True: Exit Function
        End If
    Next i
End Function

' ==================== PROPERTY READ (robust) ====================
Private Function ReadPrp(swModel As Object, confName As String, prp As String) As String
    On Error GoTo Fallback

    Dim mgr As Object
    Set mgr = swModel.Extension.CustomPropertyManager(confName)
    If mgr Is Nothing Then GoTo Fallback

    Dim ok As Boolean
    Dim valOut As String, resOut As String, linkOut As String

    ' Newer API (all ByRef)
    Err.Clear
    ok = mgr.Get6(prp, False, valOut, resOut, linkOut)
    If Err.Number = 0 Then
        ReadPrp = IIf(Len(resOut) > 0, resOut, valOut)
        GoTo ResolveLinkIfNeeded
    End If

    ' Older API
    Err.Clear
    valOut = "": resOut = ""
    ok = mgr.Get5(prp, False, valOut, resOut)
    If Err.Number = 0 Then
        ReadPrp = IIf(Len(resOut) > 0, resOut, valOut)
        GoTo ResolveLinkIfNeeded
    End If

    ' Legacy API
    Dim resolved As String, valueOnly As String
    resolved = "": valueOnly = ""
    ok = mgr.Get3(prp, False, resolved, valueOnly)
    If ok Then
        ReadPrp = IIf(Len(resolved) > 0, resolved, valueOnly)
    End If

ResolveLinkIfNeeded:
    ' If the value itself is a $PRP:"..." link, resolve the target
    If InStr(1, ReadPrp, "$PRP", vbTextCompare) > 0 Then
        Dim target As String, linked As String
        target = ExtractQuotedName(ReadPrp)
        If Len(target) > 0 Then
            linked = ReadPrp(swModel, confName, target)  ' recursive resolve
            If Len(linked) = 0 And LCase$(target) = LCase$("SW-File Name") Then
                linked = StripExt(swModel.GetTitle)
            End If
            If Len(linked) > 0 Then ReadPrp = linked
        End If
    End If
    Exit Function

Fallback:
    ReadPrp = ""
End Function

Private Function ExtractQuotedName(s As String) As String
    Dim a As Long, b As Long
    a = InStr(1, s, """")
    If a > 0 Then
        b = InStr(a + 1, s, """")
        If b > a Then ExtractQuotedName = Mid$(s, a + 1, b - a - 1)
    End If
End Function

' ==================== EXPORT DATA HELPERS ====================
Private Function TryCreatePdfData(swApp As Object) As Object
    On Error Resume Next
    ' swExportPdfData is typically enum 0, but GetExportFileData will pick by type name internally
    Set TryCreatePdfData = swApp.GetExportFileData(0)
    On Error GoTo 0
End Function

Private Function TryCreateStepData(swApp As Object) As Object
    On Error Resume Next
    ' On many versions STEP is 6; if not available this returns Nothing and we fall back to SaveAs3
    Set TryCreateStepData = swApp.GetExportFileData(6)
    On Error GoTo 0
End Function

' ==================== PATH/NAME HELPERS ====================
Private Function BuildBaseName(partNo As String, rev As String) As String
    BuildBaseName = SanitizeFile(partNo) & "-Rev " & SanitizeFile(rev)
End Function

Private Function ResolveOutDir(swModel As Object) As String
    If Len(EXPORT_DIR) > 0 Then
        ResolveOutDir = EXPORT_DIR
    Else
        Dim p As String
        p = swModel.GetPathName
        If Len(p) = 0 Then
            ResolveOutDir = CreateObject("Scripting.FileSystemObject").GetSpecialFolder(2) ' Temp
        Else
            ResolveOutDir = Left$(p, InStrRev(p, "\") - 1)
        End If
    End If
End Function

Private Sub EnsureDir(path As String)
    On Error Resume Next
    If Len(Dir$(path, vbDirectory)) = 0 Then MkDir path
    On Error GoTo 0
End Sub

Private Sub DeleteIfExists(path As String)
    On Error Resume Next
    If Len(Dir$(path)) > 0 Then
        ' clear read-only if needed
        SetAttr path, vbNormal
        Kill path
    End If
    On Error GoTo 0
End Sub

Private Function StripExt(title As String) As String
    Dim i As Long: i = InStrRev(title, ".")
    StripExt = IIf(i > 0, Left$(title, i - 1), title)
End Function

Private Function SanitizeFile(s As String) As String
    Dim bad As Variant, i As Long
    bad = Array("\", "/", ":", "*", "?", """", "<", ">", "|")
    SanitizeFile = Trim$(s)
    For i = LBound(bad) To UBound(bad)
        SanitizeFile = Replace(SanitizeFile, bad(i), "_")
    Next i
End Function

