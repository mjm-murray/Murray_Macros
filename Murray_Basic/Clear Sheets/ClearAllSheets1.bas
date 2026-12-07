Attribute VB_Name = "ClearAllSheets1"
Option Explicit

' swTableAnnotationType_e (SolidWorks constants)
' Revision Block table annotation type = 3
Private Const swTableAnnotation_RevisionBlock As Long = 3

Sub main()
    Dim swApp As Object
    Dim swModel As Object
    Dim swDraw As Object
    Dim swSheet As Object

    Dim vSheetNames As Variant
    Dim vProps As Variant
    Dim dWidth As Double
    Dim dHeight As Double
    Dim i As Long

    Set swApp = Application.SldWorks
    Set swModel = swApp.ActiveDoc

    ' Basic check for Drawing document
    If swModel Is Nothing Then Exit Sub
    If swModel.GetType <> 3 Then ' 3 = swDocDRAWING
        MsgBox "Please run this in a Drawing."
        Exit Sub
    End If

    Set swDraw = swModel
    vSheetNames = swDraw.GetSheetNames

    ' Loop through every sheet
    For i = 0 To UBound(vSheetNames)
        swDraw.ActivateSheet vSheetNames(i)
        Set swSheet = swDraw.GetCurrentSheet

        ' 0) Delete revision tables (do this BEFORE stripping sheet format)
        DeleteRevisionTablesOnSheet swDraw, swModel, swSheet

        ' 1) Capture sheet size (vProps(5) = Width, vProps(6) = Height)
        vProps = swSheet.GetProperties
        dWidth = vProps(5)
        dHeight = vProps(6)

        ' 2) Remove Sheet Format (Title block/Border) while keeping size
        ' Paper size = 12 (user-defined/custom), Template = 0 (none), TemplateName = ""
        swDraw.SetupSheet5 vSheetNames(i), 12, 0, vProps(2), vProps(3), True, "", dWidth, dHeight, "Default", True

        ' 2b) Also hide sheet format display toggle (belt + suspenders)
        On Error Resume Next
        swSheet.SheetFormatVisible = False
        On Error GoTo 0

        ' 3) Delete Model Views
        Dim curView As Object
        Set curView = swDraw.GetFirstView          ' Sheet itself
        Set curView = curView.GetNextView          ' First actual model view

        swModel.ClearSelection2 True
        Do While Not curView Is Nothing
            swModel.Extension.SelectByID2 curView.GetName2, "DRAWINGVIEW", 0, 0, 0, True, 0, Nothing, 0
            Set curView = curView.GetNextView
        Loop
        swModel.EditDelete

        ' 4) Delete remaining annotations/notes/dimensions/etc.
        ' (This will nuke anything left that can be selected)
        swModel.Extension.SelectAll
        swModel.EditDelete

        ' 5) Target "hard-to-reach" table features in the Feature Tree
        ClearTableFeatures swModel

        ' 6) Run the revision-table delete again after format removal (some templates reattach)
        DeleteRevisionTablesOnSheet swDraw, swModel, swSheet
    Next i

    swModel.ForceRebuild3 True
    MsgBox "Sheet size preserved. Sheet format removed. Revision tables deleted. All content cleared.", vbInformation
End Sub

' Deletes revision tables robustly by scanning table annotations on the sheet view
' (Works even when ISheet.RevisionTable returns Nothing because it’s a Revision Block table)
Private Sub DeleteRevisionTablesOnSheet(ByVal swDraw As Object, ByVal swModel As Object, ByVal swSheet As Object)
    Dim sheetName As String
    sheetName = swSheet.GetName

    Dim vAllSheets As Variant
    Dim vViews As Variant
    Dim i As Long, j As Long

    Dim swSheetView As Object
    Dim vTables As Variant
    Dim swTableAnn As Object
    Dim swAnn As Object

    On Error Resume Next
    vAllSheets = swDraw.GetViews
    On Error GoTo 0

    If IsEmpty(vAllSheets) Then Exit Sub

    For i = 0 To UBound(vAllSheets)
        vViews = vAllSheets(i)
        If Not IsEmpty(vViews) Then
            Set swSheetView = vViews(0) ' sheet view

            ' Match the sheet view name to the sheet name
            If UCase$(swSheetView.Name) = UCase$(sheetName) Then
                On Error Resume Next
                vTables = swSheetView.GetTableAnnotations
                On Error GoTo 0

                If Not IsEmpty(vTables) Then
                    For j = 0 To UBound(vTables)
                        Set swTableAnn = vTables(j)

                        ' Delete Revision Block tables
                        If swTableAnn.Type = swTableAnnotation_RevisionBlock Then
                            Set swAnn = swTableAnn.GetAnnotation
                            swModel.ClearSelection2 True
                            swAnn.Select3 False, Nothing
                            swModel.EditDelete
                        End If
                    Next j
                End If

                Exit Sub
            End If
        End If
    Next i
End Sub

Sub ClearTableFeatures(swModel As Object)
    Dim swFeat As Object
    Dim t As String

    Set swFeat = swModel.FirstFeature
    Do While Not swFeat Is Nothing
        t = swFeat.GetTypeName2

        ' Targeting tables that can cling to the tree
        If t = "RevisionTableFeat" Or t = "BomFeat" Or t = "GeneralTableFeat" Then
            swFeat.Select2 False, 0
            swModel.EditDelete
        End If

        Set swFeat = swFeat.GetNextFeature
    Loop
End Sub

