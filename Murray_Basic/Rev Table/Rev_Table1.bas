Attribute VB_Name = "Rev_Table1"
Option Explicit

'========================
' DRAWING REVISION SETTINGS
'========================
Const REV_VALUE As String = "1"
Const REV_DESCRIPTION As String = "ORIGINAL RELEASE"

Const FILL_DATE_CELL As Boolean = True
Const REV_DATE_FORMAT As String = "yyyy-mm-dd" 'VBA Format(Date, ...)

' 0-based column indices in YOUR revision table template
Const COL_REV As Long = 0
Const COL_DESC As Long = 1
Const COL_DATE As Long = 2
Const COL_APPROVED As Long = 3

'========================
' REV TABLE INSERT SETTINGS (from Macro 1)
'========================
Const REV_TABLE_TEMPLATE_PATH As String = "C:\Nevados Vault\Templates\Tables\Rev_Table_Nevados.sldrevtbt"

'========================
' MAIN
'========================
Sub main()

    Dim swApp As SldWorks.SldWorks
    Dim swModel As SldWorks.ModelDoc2

    Set swApp = Application.SldWorks
    Set swModel = swApp.ActiveDoc

    If swModel Is Nothing Then Exit Sub

    Select Case swModel.GetType

        Case swDocumentTypes_e.swDocPART, swDocumentTypes_e.swDocASSEMBLY
            ProcessPartOrAssembly swApp, swModel

        Case swDocumentTypes_e.swDocDRAWING
            ProcessDrawingRevision swApp, swModel

        Case Else
            Exit Sub
    End Select

End Sub

'========================
' PART / ASSEMBLY PROCESSING
'========================
Private Sub ProcessPartOrAssembly(ByVal swApp As SldWorks.SldWorks, ByVal swModel As SldWorks.ModelDoc2)

    Dim swCustPropMgr As SldWorks.CustomPropertyManager
    Dim vConfigNames As Variant
    Dim vConfigPropNames As Variant
    Dim i As Long, j As Long
    Dim lErrors As Long, lWarnings As Long

    Dim fileName As String
    fileName = GetModelFileName(swModel)

    '---- ORIGINAL BEHAVIOR: delete ALL configuration-specific custom properties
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

    '---- NEW BEHAVIOR: file-level Custom properties (Custom tab)
    Set swCustPropMgr = swModel.Extension.CustomPropertyManager("")

    '1) PartNo = $PRP:"SW-File Name"
    swCustPropMgr.Add3 "PartNo", swCustomInfoType_e.swCustomInfoText, _
        "$PRP:""SW-File Name""", swCustomPropertyAddOption_e.swCustomPropertyReplaceValue

    '2) Material = SW-Material@<filename>
    swCustPropMgr.Add3 "Material", swCustomInfoType_e.swCustomInfoText, _
        "SW-Material@" & fileName, swCustomPropertyAddOption_e.swCustomPropertyReplaceValue

    '3) Delete Weight if it exists
    swCustPropMgr.Delete2 "Weight"

    '4) Mass = SW-Mass@<filename>
    swCustPropMgr.Add3 "Mass", swCustomInfoType_e.swCustomInfoText, _
        "SW-Mass@" & fileName, swCustomPropertyAddOption_e.swCustomPropertyReplaceValue

    '5) Watermark: add only if missing; leave blank
    swCustPropMgr.Add3 "Watermark", swCustomInfoType_e.swCustomInfoText, _
        "", swCustomPropertyAddOption_e.swCustomPropertyOnlyIfNew

    swModel.EditRebuild3

    If swModel.Save3(swSaveAsOptions_e.swSaveAsOptions_Silent, lErrors, lWarnings) = False Then
        swApp.SendMsgToUser2 "Error: Failed to save model document '" & swModel.GetTitle & "'.", _
            swMessageBoxIcon_e.swMbStop, swMessageBoxBtn_e.swMbOk
        Exit Sub
    End If

End Sub

'========================
' DRAWING PROCESSING (REV TABLE)
'========================
Private Sub ProcessDrawingRevision(ByVal swApp As SldWorks.SldWorks, ByVal swModel As SldWorks.ModelDoc2)

    Dim swDraw As SldWorks.DrawingDoc
    Set swDraw = swModel

    Dim swSheet As SldWorks.Sheet
    Dim swRevTable As SldWorks.RevisionTableAnnotation

    Dim vSheets As Variant
    Dim activeSheetName As String

    activeSheetName = swDraw.GetCurrentSheet().GetName()

    'Try active sheet first
    Set swSheet = swDraw.GetCurrentSheet()
    Set swRevTable = swSheet.RevisionTable

    'Fallback to first sheet if needed
    If swRevTable Is Nothing Then
        vSheets = swDraw.GetSheetNames
        If IsEmpty(vSheets) = False Then
            Set swSheet = swDraw.Sheet(CStr(vSheets(0)))
            If Not swSheet Is Nothing Then
                Set swRevTable = swSheet.RevisionTable
            End If
        End If
    End If

    'If still no rev table, INSERT one (Macro 1 behavior)
    If swRevTable Is Nothing Then
        Dim revTableAnno As SldWorks.RevisionTableAnnotation
        swDraw.ActivateSheet swSheet.GetName

        Set revTableAnno = swSheet.InsertRevisionTable2(True, 0, 0, swBOMConfigurationAnchor_BottomLeft, _
                                                        REV_TABLE_TEMPLATE_PATH, swRevisionTableSymbolShape_e.swRevisionTable_CircleSymbol, True)

        'Set symbol shape preference (Macro 1 behavior)
        Call swModel.Extension.SetUserPreferenceInteger(swUserPreferenceIntegerValue_e.swRevisionTableSymbolShape, 0, _
                                                       swRevisionTableSymbolShape_e.swRevisionTable_CircleSymbol)

        'Re-acquire
        Set swRevTable = swSheet.RevisionTable
    End If

    If swRevTable Is Nothing Then
        swApp.SendMsgToUser2 "No revision table found (and insert failed).", _
            swMessageBoxIcon_e.swMbStop, swMessageBoxBtn_e.swMbOk
        Exit Sub
    End If

    Dim approvedBy As String
    approvedBy = GetApprovedByFromModel(swModel)  ' <-- M.MURRAY from SW "Last Saved By"

    If InsertOrUpdateRevisionLine(swRevTable, REV_VALUE, REV_DESCRIPTION, approvedBy) = False Then
        swApp.SendMsgToUser2 "Failed to insert/update revision '" & REV_VALUE & "'.", _
            swMessageBoxIcon_e.swMbStop, swMessageBoxBtn_e.swMbOk
        Exit Sub
    End If

    swModel.EditRebuild3

    Dim lErrors As Long, lWarnings As Long
    If swModel.Save3(swSaveAsOptions_e.swSaveAsOptions_Silent, lErrors, lWarnings) = False Then
        swApp.SendMsgToUser2 "Error: Failed to save drawing document '" & swModel.GetTitle & "'.", _
            swMessageBoxIcon_e.swMbStop, swMessageBoxBtn_e.swMbOk
        Exit Sub
    End If

    'Return to the originally active sheet (best-effort)
    On Error Resume Next
    swDraw.ActivateSheet activeSheetName
    On Error GoTo 0

End Sub

Private Function InsertOrUpdateRevisionLine( _
    ByVal swRevTable As SldWorks.RevisionTableAnnotation, _
    ByVal revName As String, _
    ByVal desc As String, _
    ByVal approvedBy As String) As Boolean

    Dim swTableAnn As SldWorks.TableAnnotation
    Set swTableAnn = swRevTable

    Dim rowIndex As Long
    rowIndex = FindRevisionRowIndex(swRevTable, revName)

    'If not found, add it
    If rowIndex = -1 Then
        Dim revId As Long
        revId = swRevTable.AddRevision(revName)

        If revId = 0 Then
            InsertOrUpdateRevisionLine = False
            Exit Function
        End If

        rowIndex = swRevTable.GetRowNumberForId(revId)
        If rowIndex = -1 Then
            InsertOrUpdateRevisionLine = False
            Exit Function
        End If
    End If

    Dim colCount As Long
    colCount = swTableAnn.ColumnCount

    'DESCRIPTION
    If COL_DESC <= colCount - 1 Then
        swTableAnn.Text(rowIndex, COL_DESC) = desc
    End If

    'DATE
    If FILL_DATE_CELL Then
        If COL_DATE <= colCount - 1 Then
            swTableAnn.Text(rowIndex, COL_DATE) = Format(Date, REV_DATE_FORMAT)
        End If
    End If

    'APPROVED BY
    If COL_APPROVED <= colCount - 1 Then
        swTableAnn.Text(rowIndex, COL_APPROVED) = approvedBy
    End If

    'Force the revision entry row to NOT be bold (row 0 is header in your template)
    If rowIndex > 0 Then
        Dim tf As SldWorks.TextFormat
        Dim c As Long

        On Error Resume Next
        For c = 0 To colCount - 1
            Set tf = swTableAnn.GetCellTextFormat(rowIndex, c)
            If Not tf Is Nothing Then
                tf.Bold = False
                swTableAnn.SetCellTextFormat rowIndex, c, False, tf  'UseDoc = False to override doc/table defaults
            End If
        Next c
        On Error GoTo 0
    End If

    InsertOrUpdateRevisionLine = True

End Function

Private Function FindRevisionRowIndex( _
    ByVal swRevTable As SldWorks.RevisionTableAnnotation, _
    ByVal revName As String) As Long

    Dim swTableAnn As SldWorks.TableAnnotation
    Set swTableAnn = swRevTable

    Dim i As Long
    For i = 0 To swTableAnn.RowCount - 1

        Dim revId As Long
        revId = swRevTable.GetIdForRowNumber(i)

        If revId <> 0 Then
            Dim existingRev As String
            existingRev = swRevTable.GetRevisionForId(revId)

            If StrComp(existingRev, revName, vbTextCompare) = 0 Then
                FindRevisionRowIndex = i
                Exit Function
            End If
        End If

    Next i

    FindRevisionRowIndex = -1

End Function

'========================
' APPROVED BY HELPERS
'========================
Private Function GetApprovedByFromModel(ByVal swModel As SldWorks.ModelDoc2) As String
    'Uses Summary Info "Last Saved By" and converts e.g. "MikeMurray" -> "M.MURRAY"
    Dim savedBy As String
    On Error Resume Next
    savedBy = swModel.SummaryInfo(swSummInfoField_e.swSumInfoSavedBy)
    On Error GoTo 0

    GetApprovedByFromModel = FormatAsInitialLast(savedBy)

    'Fallback if still blank for any reason
    If Len(GetApprovedByFromModel) = 0 Then
        GetApprovedByFromModel = "TBD"
    End If
End Function

Private Function FormatAsInitialLast(ByVal rawName As String) As String
    Dim s As String
    s = Trim$(rawName)

    If Len(s) = 0 Then
        FormatAsInitialLast = ""
        Exit Function
    End If

    'Strip domain if present: DOMAIN\user
    Dim p As Long
    p = InStrRev(s, "\")
    If p > 0 Then s = Mid$(s, p + 1)

    'Turn CamelCase into spaced words: MikeMurray -> Mike Murray
    s = CamelCaseToSpaced(s)

    'If still no space, try common separators
    s = Replace(s, "_", " ")
    s = Replace(s, ".", " ")

    'VBA-only trim + collapse multiple spaces (no Excel WorksheetFunction dependency)
    s = TrimAndCollapseSpaces(s)

    Dim parts As Variant
    parts = Split(s, " ")

    Dim firstName As String, lastName As String
    If UBound(parts) >= 1 Then
        firstName = CStr(parts(0))
        lastName = CStr(parts(UBound(parts)))
        FormatAsInitialLast = UCase$(Left$(firstName, 1) & "." & lastName)
    Else
        'No last name detected; best-effort
        FormatAsInitialLast = UCase$(s)
    End If
End Function

Private Function CamelCaseToSpaced(ByVal s As String) As String
    Dim i As Long, ch As String, prev As String
    Dim out As String
    out = ""

    For i = 1 To Len(s)
        ch = Mid$(s, i, 1)
        If i > 1 Then prev = Mid$(s, i - 1, 1) Else prev = ""

        'Insert space before Uppercase following a lowercase: e.g. eM -> e M
        If i > 1 Then
            If ch Like "[A-Z]" And prev Like "[a-z]" Then
                out = out & " "
            End If
        End If

        out = out & ch
    Next i

    CamelCaseToSpaced = out
End Function

Private Function TrimAndCollapseSpaces(ByVal s As String) As String
    s = Trim$(s)
    Do While InStr(s, "  ") > 0
        s = Replace(s, "  ", " ")
    Loop
    TrimAndCollapseSpaces = s
End Function

'========================
' OTHER HELPERS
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

        'Remove trailing * if unsaved changes
        If Len(title) > 0 Then
            If Right$(title, 1) = "*" Then
                title = Left$(title, Len(title) - 1)
            End If
        End If

        GetModelFileName = title
    End If

End Function


